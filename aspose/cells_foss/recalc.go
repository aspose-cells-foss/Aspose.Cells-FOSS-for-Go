package cells_foss

import (
	"fmt"
	"sort"
	"strings"
)

// ---------------------------------------------------------------------------
// Dependency-ordered workbook recalculation
//
// CalculateAll evaluates every formula cell of a workbook in dependency
// order and stores the results back into the cells. The dependency graph is
// built by scanning each formula for cell references, ranges (expanded over
// existing cells only) and table structured references, including
// sheet-qualified forms. References to cells without formulas are leaves of
// the graph — their values are used as-is.
//
// Semantics worth knowing:
//
//   - Results are written with Excel's error-as-value behavior: a formula
//     that fails to evaluate (engine error) stores the #VALUE! error value.
//   - Circular references are detected; every formula cell participating in
//     a cycle, and every formula cell downstream of one, stores #VALUE!
//     (Excel marks circular chains with a warning and iterative values —
//     this library resolves them to a single #VALUE!). CalculateAll still
//     returns nil: cycles surface as cell values, not as Go errors.
//   - Shared-formula slave cells (cells with formula metadata but empty
//     GetFormula()) are skipped; only the master carries formula text.
//   - Evaluation order is deterministic: when the topological order leaves a
//     choice, cells are taken in (sheet index, row, column) order.
//   - The Modified flag of a sheet (and of the workbook) is set only when a
//     stored value actually changed, so recalculating an already-correct
//     workbook preserves byte-identical round-tripping on save.
// ---------------------------------------------------------------------------

// recalcNode is one formula cell in the dependency graph.
type recalcNode struct {
	sheet    *Worksheet
	sheetIdx int
	cell     *Cell
	row      int // 1-based
	col      int // zero-based
	indegree int // number of unsatisfied formula dependencies
}

// CalculateAll evaluates every formula cell of the workbook in dependency
// order and writes the results back into the cells, refreshing the cached
// values a save writes into the sheet XML. Cross-sheet dependencies are
// honored: a formula is only evaluated after every formula cell it refers
// to (directly or transitively, through ranges and table structured
// references) has been evaluated.
//
// Formula cells that participate in or depend on a circular reference, and
// formulas that fail to evaluate, receive the #VALUE! error value instead
// of a Go error, mirroring how Excel surfaces those failures in cells.
// Shared-formula slave cells carry no formula text and are skipped.
//
// An error is returned only for structural failures (a nil workbook).
func (wb *Workbook) CalculateAll() error {
	if wb == nil {
		return fmt.Errorf("cells_foss: workbook is nil")
	}
	recalculate(wb.Worksheets, wb, nil)
	return nil
}

// CalculateSheet recalculates the formulas of this worksheet using the
// workbook-wide dependency order, but writes results (and Modified flags)
// only for cells on this sheet. Dependencies may cross sheets: precedents
// on other sheets are read with their current in-memory values, so formula
// cells on other sheets keep whatever cached value they hold — run
// Workbook.CalculateAll when the whole workbook must refresh.
//
// Cycles and evaluation failures behave as in CalculateAll (#VALUE! is
// stored in the affected cells of this sheet). A worksheet that is not
// attached to a workbook is recalculated on its own, using only its
// intra-sheet dependencies.
func (ws *Worksheet) CalculateSheet() error {
	if ws == nil {
		return fmt.Errorf("cells_foss: worksheet is nil")
	}
	if wb := ws.parentWorkbook(); wb != nil {
		recalculate(wb.Worksheets, wb, map[*Worksheet]bool{ws: true})
		return nil
	}
	recalculate([]*Worksheet{ws}, nil, map[*Worksheet]bool{ws: true})
	return nil
}

// recalculate runs the dependency-ordered evaluation over sheets. When wb
// is non-nil it is flagged modified together with every sheet whose stored
// values change. writeOnly restricts which sheets receive written results;
// nil writes everywhere.
func recalculate(sheets []*Worksheet, wb *Workbook, writeOnly map[*Worksheet]bool) {
	nodes := collectRecalcNodes(sheets)
	if len(nodes) == 0 {
		return
	}

	// Index nodes by cell so dependencies can be linked.
	nodeByCell := make(map[*Cell]int, len(nodes))
	for i, n := range nodes {
		nodeByCell[n.cell] = i
	}

	// Build edges: dependent indegrees, dependent lists per predecessor.
	dependents := make([][]int, len(nodes))
	for i, n := range nodes {
		seen := make(map[int]bool)
		for _, dep := range formulaDepCells(n.cell.GetFormula(), n.sheet) {
			di, ok := nodeByCell[dep]
			if !ok || seen[di] {
				continue // leaf (non-formula cell) or duplicate edge
			}
			seen[di] = true
			dependents[di] = append(dependents[di], i)
			nodes[i].indegree++
		}
	}

	// Kahn's algorithm, always releasing the ready node with the smallest
	// (sheet index, row, column) key so the order is deterministic.
	less := func(a, b *recalcNode) bool {
		if a.sheetIdx != b.sheetIdx {
			return a.sheetIdx < b.sheetIdx
		}
		if a.row != b.row {
			return a.row < b.row
		}
		return a.col < b.col
	}
	var ready []*recalcNode
	for _, n := range nodes {
		if n.indegree == 0 {
			ready = append(ready, n)
		}
	}
	evaluated := 0
	for len(ready) > 0 {
		best := 0
		for i, n := range ready {
			if less(n, ready[best]) {
				best = i
			}
		}
		n := ready[best]
		ready = append(ready[:best], ready[best+1:]...)

		// Evaluation has no side effects beyond the stored result, so a
		// node whose sheet is filtered out (CalculateSheet) is only walked
		// for ordering — its cached value is left untouched.
		if writeOnly == nil || writeOnly[n.sheet] {
			v, err := CalculateFormula(n.cell.GetFormula(), n.sheet)
			if err != nil {
				v = ErrValue // engine failures surface as #VALUE!, Excel-style
			}
			storeRecalcResult(n, v, wb, writeOnly)
		}
		evaluated++

		for _, di := range dependents[nodeByCell[n.cell]] {
			nodes[di].indegree--
			if nodes[di].indegree == 0 {
				ready = append(ready, nodes[di])
			}
		}
	}

	// Whatever is left participates in a cycle or depends on one.
	if evaluated < len(nodes) {
		for _, n := range nodes {
			if n.indegree > 0 {
				storeRecalcResult(n, ErrValue, wb, writeOnly)
			}
		}
	}
}

// collectRecalcNodes returns every formula cell of sheets as a graph node,
// ordered by (sheet index, row, column).
func collectRecalcNodes(sheets []*Worksheet) []*recalcNode {
	var nodes []*recalcNode
	for si, ws := range sheets {
		if ws == nil || ws.cells == nil {
			continue
		}
		var sheetNodes []*recalcNode
		for _, cell := range ws.Cells().All() {
			if cell.GetFormula() == "" {
				continue // constants and shared-formula slaves are leaves
			}
			col, row, err := parseRefStrict(cell.Ref)
			if err != nil {
				continue
			}
			sheetNodes = append(sheetNodes, &recalcNode{
				sheet: ws, sheetIdx: si, cell: cell, row: row, col: col,
			})
		}
		sort.Slice(sheetNodes, func(i, j int) bool {
			if sheetNodes[i].row != sheetNodes[j].row {
				return sheetNodes[i].row < sheetNodes[j].row
			}
			return sheetNodes[i].col < sheetNodes[j].col
		})
		nodes = append(nodes, sheetNodes...)
	}
	return nodes
}

// storeRecalcResult writes an evaluation result into the node's cell unless
// the sheet is filtered out or the value is unchanged. Changed cells flag
// their sheet (and workbook) modified so a save regenerates the sheet XML
// with the fresh cached value.
func storeRecalcResult(n *recalcNode, v interface{}, wb *Workbook, writeOnly map[*Worksheet]bool) {
	if writeOnly != nil && !writeOnly[n.sheet] {
		return
	}
	if recalcValuesEqual(n.cell.Value, v) {
		return
	}
	n.cell.Value = v
	n.sheet.Modified = true
	if wb != nil {
		wb.Modified = true
	}
}

// recalcValuesEqual reports whether a freshly computed result matches the
// value already stored in a cell, so a no-op recalculation leaves the
// sheet's Modified flag (and its preserved source XML) alone.
func recalcValuesEqual(a, b interface{}) bool {
	if a == nil || b == nil {
		return a == nil && b == nil
	}
	switch av := a.(type) {
	case float64:
		bv, ok := b.(float64)
		return ok && av == bv
	case string:
		bv, ok := b.(string)
		return ok && av == bv
	case bool:
		bv, ok := b.(bool)
		return ok && av == bv
	case ErrorValue:
		bv, ok := b.(ErrorValue)
		return ok && av == bv
	}
	return false
}

// ---------------------------------------------------------------------------
// Formula dependency scanning
// ---------------------------------------------------------------------------

// formulaDepCells extracts the existing cells a formula text depends on:
// plain references ("A1"), ranges ("A1:B5", expanded over existing cells
// only), sheet-qualified forms ("Sheet2!A1", "'My Sheet'!B2:C3") and table
// structured references ("Sales[Amount]"). Text inside string literals is
// ignored and function names are skipped. The scan is deliberately
// generous: any token shaped like a reference counts, which can only add
// harmless extra ordering edges.
func formulaDepCells(formula string, home *Worksheet) []*Cell {
	wb := home.parentWorkbook()
	seen := make(map[*Cell]bool)
	var out []*Cell
	add := func(c *Cell) {
		if c != nil && !seen[c] {
			seen[c] = true
			out = append(out, c)
		}
	}

	i := 0
	for i < len(formula) {
		c := formula[i]
		switch {
		case c == '"': // string literal: skip, honoring "" escapes
			i++
			for i < len(formula) {
				if formula[i] == '"' {
					if i+1 < len(formula) && formula[i+1] == '"' {
						i += 2
						continue
					}
					i++
					break
				}
				i++
			}
		case c == '\'': // quoted sheet name: 'My Sheet'!B2:C3
			name, next, ok := scanQuotedSheetName(formula, i)
			if !ok {
				i++
				continue
			}
			i = next
			if wb != nil {
				if sheet := findSheetByName(wb, name); sheet != nil {
					i = scanRefOrRange(formula, i, sheet, add)
				}
			}
		case c == '$':
			i++
		case isASCIILetter(c) || c == '_':
			start := i
			for i < len(formula) && (isASCIILetter(formula[i]) || isASCIIDigit(formula[i]) ||
				formula[i] == '_' || formula[i] == '.' || formula[i] == '$') {
				i++
			}
			// A digit directly before the token means it is the exponent
			// part of a numeric literal (1e5), not a reference.
			if start > 0 && (isASCIIDigit(formula[start-1]) || formula[start-1] == '.') {
				continue
			}
			name := formula[start:i]
			j := skipFormulaSpaces(formula, i)
			if j < len(formula) {
				switch formula[j] {
				case '(':
					continue // function call: operands are scanned normally
				case '!':
					if wb != nil {
						if sheet := findSheetByName(wb, name); sheet != nil {
							i = scanRefOrRange(formula, j+1, sheet, add)
						}
					}
					continue
				case '[':
					if end, ok := matchBracketEnd(formula, j); ok {
						if sr, isRef, err := resolveStructuredRefArg(formula[start:end], home); isRef && err == nil {
							for _, c := range sr.cells {
								add(c)
							}
						}
						i = end
					}
					continue
				}
			}
			// Plain reference or range on the home sheet. Underscores and
			// dots mark defined names, not A1 references.
			if strings.ContainsAny(name, "_.") {
				continue
			}
			clean := strings.ReplaceAll(name, "$", "")
			if _, _, err := parseRefStrict(clean); err != nil {
				continue // TRUE/FALSE, sheet-less names, …
			}
			k := skipFormulaSpaces(formula, i)
			if k < len(formula) && formula[k] == ':' {
				k = skipFormulaSpaces(formula, k+1)
				s2 := k
				for k < len(formula) && (isASCIILetter(formula[k]) || isASCIIDigit(formula[k]) || formula[k] == '$') {
					k++
				}
				second := strings.ReplaceAll(formula[s2:k], "$", "")
				if sCol, sRow, eCol, eRow, err := rangeBounds(clean + ":" + second); err == nil {
					for _, cell := range rangeCells(home, sCol, sRow, eCol, eRow) {
						add(cell)
					}
					i = k
					continue
				}
			}
			if cell, err := home.Cells().Get(clean); err == nil {
				add(cell)
			}
		default:
			i++
		}
	}
	return out
}

// scanQuotedSheetName reads a quoted sheet name ('My Sheet', ” escapes a
// quote) at pos and requires the '!' that makes it a sheet-qualified
// reference. It returns the sheet name and the position just past the '!'.
func scanQuotedSheetName(s string, pos int) (name string, next int, ok bool) {
	var b strings.Builder
	i := pos + 1
	closed := false
	for i < len(s) {
		if s[i] == '\'' {
			if i+1 < len(s) && s[i+1] == '\'' {
				b.WriteByte('\'')
				i += 2
				continue
			}
			i++
			closed = true
			break
		}
		b.WriteByte(s[i])
		i++
	}
	if !closed {
		return "", pos + 1, false
	}
	j := skipFormulaSpaces(s, i)
	if j >= len(s) || s[j] != '!' {
		return "", pos + 1, false
	}
	return b.String(), j + 1, true
}

// scanRefOrRange consumes an A1 reference or A1:B2 range (with optional $
// anchors) at pos, adding the existing cells of sheet it covers, and
// returns the position just past what was consumed.
func scanRefOrRange(s string, pos int, sheet *Worksheet, add func(*Cell)) int {
	pos = skipFormulaSpaces(s, pos)
	start := pos
	for pos < len(s) && (isASCIILetter(s[pos]) || isASCIIDigit(s[pos]) || s[pos] == '$') {
		pos++
	}
	first := strings.ReplaceAll(s[start:pos], "$", "")
	if first == "" {
		return pos
	}
	k := skipFormulaSpaces(s, pos)
	if k < len(s) && s[k] == ':' {
		k = skipFormulaSpaces(s, k+1)
		s2 := k
		for k < len(s) && (isASCIILetter(s[k]) || isASCIIDigit(s[k]) || s[k] == '$') {
			k++
		}
		second := strings.ReplaceAll(s[s2:k], "$", "")
		if second != "" {
			if sCol, sRow, eCol, eRow, err := rangeBounds(first + ":" + second); err == nil {
				for _, cell := range rangeCells(sheet, sCol, sRow, eCol, eRow) {
					add(cell)
				}
				return k
			}
		}
	}
	if _, _, err := parseRefStrict(first); err == nil {
		if cell, cerr := sheet.Cells().Get(first); cerr == nil {
			add(cell)
		}
	}
	return pos
}

// skipFormulaSpaces returns the index of the first non-blank character at
// or after pos.
func skipFormulaSpaces(s string, pos int) int {
	for pos < len(s) && (s[pos] == ' ' || s[pos] == '\t') {
		pos++
	}
	return pos
}

// findSheetByName returns the worksheet named name (case-insensitive), or
// nil when the workbook has no such sheet.
func findSheetByName(wb *Workbook, name string) *Worksheet {
	for _, s := range wb.Worksheets {
		if strings.EqualFold(s.Name, name) {
			return s
		}
	}
	return nil
}
