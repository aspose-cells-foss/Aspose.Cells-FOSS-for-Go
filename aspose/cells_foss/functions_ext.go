package cells_foss

import (
	"errors"
	"fmt"
	"math"
	"sort"
	"strconv"
	"strings"
	"time"
	"unicode/utf8"
)

// ---------------------------------------------------------------------------
// Extended function library
//
// Functions registered in extFunctions are dispatched from calculateFormula
// with the raw (unevaluated) argument list, exactly like the built-in raw-arg
// functions (IF, COUNTIF, …). Every implementation follows the engine's
// conventions: an ErrorValue argument propagates as the result value,
// argument-count and type failures are Go errors surfaced as *FormulaError,
// and Excel error semantics are expressed as ErrorValue results (#VALUE!,
// #DIV/0!, #NUM!, #N/A) rather than failures.
// ---------------------------------------------------------------------------

type extFuncImpl func(args []string, ws *Worksheet) (interface{}, error)

// extFunctions maps upper-cased function names to their implementations.
// The map is filled in init() because some implementations reach back into
// the evaluator, which consults the map — a package-level initializer would
// form an initialization cycle.
var extFunctions map[string]extFuncImpl

func init() {
	extFunctions = map[string]extFuncImpl{
		// Aggregation with criteria.
		"SUMIF":      sumIfFunc,
		"COUNTIFS":   countIfsFunc,
		"SUMIFS":     sumIfsFunc,
		"AVERAGEIF":  averageIfFunc,
		"AVERAGEIFS": averageIfsFunc,
		"MAXIFS":     maxIfsFunc,
		"MINIFS":     minIfsFunc,
		// Logic.
		"IFERROR": ifErrorFunc,
		"IFNA":    ifNaFunc,
		"IFS":     ifsFunc,
		// Math.
		"INT":        intFunc,
		"MOD":        modFunc,
		"SUMPRODUCT": sumProductFunc,
		// Text.
		"TRIM":        trimFunc,
		"SUBSTITUTE":  substituteFunc,
		"FIND":        findFunc,
		"SEARCH":      searchFunc,
		"REPT":        reptFunc,
		"VALUE":       valueFunc,
		"EXACT":       exactFunc,
		"CONCATENATE": concatFunc,
		"TEXT":        textFunc,
		// Date and time (1900 serial system).
		"DATE":   dateFunc,
		"YEAR":   yearFunc,
		"MONTH":  monthFunc,
		"DAY":    dayFunc,
		"HOUR":   hourFunc,
		"MINUTE": minuteFunc,
		"SECOND": secondFunc,
		"TODAY":  todayFunc,
		"NOW":    nowFunc,
	}
}

// ---------------------------------------------------------------------------
// Argument helpers
// ---------------------------------------------------------------------------

// extEval evaluates one raw argument. An ErrorValue result is reported
// through fe so callers can propagate it Excel-style; evaluation failures
// (missing cells, bad syntax) come back as err.
func extEval(arg string, ws *Worksheet) (v interface{}, fe ErrorValue, err error) {
	v, err = evaluateValue(strings.TrimSpace(arg), ws)
	if err != nil {
		return nil, "", err
	}
	if e, ok := v.(ErrorValue); ok {
		return nil, e, nil
	}
	return v, "", nil
}

// extNumeric evaluates one raw argument and coerces it to a number. Text
// that does not parse as a number is the #VALUE! error value, like Excel.
func extNumeric(arg string, ws *Worksheet) (f float64, fe ErrorValue, err error) {
	v, fe, err := extEval(arg, ws)
	if fe != "" || err != nil {
		return 0, fe, err
	}
	f, ok := toFloat64(v)
	if !ok {
		return 0, ErrValue, nil
	}
	if math.IsNaN(f) || math.IsInf(f, 0) {
		return 0, ErrNum, nil
	}
	return f, "", nil
}

// extText evaluates one raw argument and coerces it to text using the same
// conversion as the & operator (numbers keep Excel's 15-digit rendering).
func extText(arg string, ws *Worksheet) (s string, fe ErrorValue, err error) {
	v, fe, err := extEval(arg, ws)
	if fe != "" || err != nil {
		return "", fe, err
	}
	return cellToString(v), "", nil
}

// extArgError reports a wrong argument count as an engine failure.
func extArgError(name, want string, args []string) error {
	return fmt.Errorf("formula: %s requires %s arguments, got %d", name, want, len(args))
}

// extNoArgs reports whether args is an empty argument list. TODAY() splits
// into [""], which counts as no arguments.
func extNoArgs(args []string) bool {
	return len(args) == 0 || (len(args) == 1 && strings.TrimSpace(args[0]) == "")
}

// normalizeCriteriaText prepares a raw criteria argument for
// matchesCriteria: a fully quoted literal is unquoted ("" is an escaped
// quote), and a quoted comparison like ">5" keeps its operator outside the
// quotes.
func normalizeCriteriaText(raw string) string {
	criteria := strings.TrimSpace(raw)
	if len(criteria) >= 2 && criteria[0] == '"' && isSingleQuotedLiteral(criteria) {
		return unquoteFormulaString(criteria)
	}
	if len(criteria) >= 2 && criteria[0] == '"' && criteria[len(criteria)-1] == '"' {
		return criteria[1 : len(criteria)-1]
	}
	return criteria
}

// cellOffset is a position relative to a range's top-left cell.
type cellOffset struct{ dr, dc int }

// extRangeCells resolves a range or structured-reference argument to the
// target sheet, its existing cells, and the inclusive bounds of the full
// rectangle (zero-based columns, 1-based rows). An empty structured-ref
// selection yields inverted row bounds (sRow > eRow) and no cells.
func extRangeCells(arg string, ws *Worksheet) (sheet *Worksheet, cells []*Cell, sCol, sRow, eCol, eRow int, err error) {
	arg = strings.TrimSpace(arg)
	if sr, isRef, srErr := resolveStructuredRefArg(arg, ws); isRef {
		if srErr != nil {
			return nil, nil, 0, 0, 0, 0, srErr
		}
		if len(sr.rows) == 0 {
			return sr.sheet, nil, sr.sCol, 1, sr.eCol, 0, nil
		}
		return sr.sheet, sr.cells, sr.sCol, sr.rows[0], sr.eCol, sr.rows[len(sr.rows)-1], nil
	}
	target, rest, err := resolveSheetRef(arg, ws)
	if err != nil {
		return nil, nil, 0, 0, 0, 0, err
	}
	sCol, sRow, eCol, eRow, err = rangeBounds(rest)
	if err != nil {
		return nil, nil, 0, 0, 0, 0, err
	}
	return target, rangeCells(target, sCol, sRow, eCol, eRow), sCol, sRow, eCol, eRow, nil
}

// extCellAt returns the existing cell at an absolute zero-based column and
// 1-based row, or nil when the position is empty.
func extCellAt(sheet *Worksheet, col, row int) *Cell {
	if col < 0 || col >= maxGridColumn || row < 1 || row > maxGridRow {
		return nil
	}
	cell, err := sheet.Cells().Get(numToCol(col) + strconv.Itoa(row))
	if err != nil {
		return nil
	}
	return cell
}

// ---------------------------------------------------------------------------
// Criteria-based aggregation
// ---------------------------------------------------------------------------

// extCritRange is one resolved (range, criteria) pair of the *IFS family.
type extCritRange struct {
	sheet      *Worksheet
	sCol, sRow int
	nRows      int
	nCols      int
	crit       string
	byOffset   map[cellOffset]interface{} // values of the existing cells
}

// extCritPairs resolves range/criteria argument pairs (args must hold an
// even number of entries) and returns them together with the sorted union
// of the offsets at which any pair holds an existing cell. All ranges must
// have the same dimensions, like in Excel; a mismatch is reported as the
// #VALUE! error value through fe. Positions where every range is blank are
// not visited — consistent with the engine's sparse COUNTIF semantics.
func extCritPairs(args []string, ws *Worksheet) (pairs []extCritRange, offsets []cellOffset, fe ErrorValue, err error) {
	if len(args)%2 != 0 {
		return nil, nil, "", fmt.Errorf("formula: expected range/criteria pairs, got %d arguments", len(args))
	}
	seen := make(map[cellOffset]bool)
	for i := 0; i < len(args); i += 2 {
		sheet, cells, sCol, sRow, eCol, eRow, rerr := extRangeCells(args[i], ws)
		if rerr != nil {
			return nil, nil, "", fmt.Errorf("formula: %w", rerr)
		}
		p := extCritRange{
			sheet:    sheet,
			sCol:     sCol,
			sRow:     sRow,
			nRows:    eRow - sRow + 1,
			nCols:    eCol - sCol + 1,
			crit:     normalizeCriteriaText(args[i+1]),
			byOffset: make(map[cellOffset]interface{}, len(cells)),
		}
		if p.nRows < 0 || p.nCols < 0 {
			p.nRows, p.nCols = 0, 0
		}
		if len(pairs) > 0 && (pairs[0].nRows != p.nRows || pairs[0].nCols != p.nCols) {
			return nil, nil, ErrValue, nil // Excel: all ranges must be the same shape
		}
		for _, cell := range cells {
			c, r, perr := parseRefStrict(cell.Ref)
			if perr != nil {
				continue
			}
			off := cellOffset{dr: r - sRow, dc: c - sCol}
			p.byOffset[off] = cell.Value
			if !seen[off] {
				seen[off] = true
				offsets = append(offsets, off)
			}
		}
		pairs = append(pairs, p)
	}
	sort.Slice(offsets, func(i, j int) bool {
		if offsets[i].dr != offsets[j].dr {
			return offsets[i].dr < offsets[j].dr
		}
		return offsets[i].dc < offsets[j].dc
	})
	return pairs, offsets, "", nil
}

// extPairsMatch reports whether every range/criteria pair matches at the
// given offset. Missing cells evaluate as blank.
func extPairsMatch(pairs []extCritRange, off cellOffset, ws *Worksheet) bool {
	for _, p := range pairs {
		if !matchesCriteria(p.byOffset[off], p.crit, ws) {
			return false
		}
	}
	return true
}

// sumIfFunc implements SUMIF(range, criteria[, sum_range]). The sum range is
// aligned to the range by its top-left cell, like in Excel; missing and
// non-numeric entries contribute 0 and an error entry propagates.
func sumIfFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 2 || len(args) > 3 {
		return nil, extArgError("SUMIF", "2 or 3", args)
	}
	_, cells, sCol, sRow, _, _, err := extRangeCells(args[0], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	crit := normalizeCriteriaText(args[1])

	var sumSheet *Worksheet
	var sumSCol, sumSRow int
	if len(args) == 3 {
		ss, _, c0, r0, _, _, err := extRangeCells(args[2], ws)
		if err != nil {
			return nil, fmt.Errorf("formula: %w", err)
		}
		sumSheet, sumSCol, sumSRow = ss, c0, r0
	}

	total := 0.0
	for _, cell := range cells {
		if !matchesCriteria(cell.Value, crit, ws) {
			continue
		}
		if sumSheet == nil {
			if f, ferr := cellToFloat(cell); ferr == nil {
				total += f
			}
			continue
		}
		c, r, perr := parseRefStrict(cell.Ref)
		if perr != nil {
			continue
		}
		target := extCellAt(sumSheet, sumSCol+(c-sCol), sumSRow+(r-sRow))
		if target == nil {
			continue // aligned cell is empty: contributes 0
		}
		if e, ok := target.Value.(ErrorValue); ok {
			return e, nil // error entries in the sum range propagate
		}
		if f, ferr := cellToFloat(target); ferr == nil {
			total += f
		}
	}
	return total, nil
}

// averageIfFunc implements AVERAGEIF(range, criteria[, average_range]).
// No matching numeric cell is the #DIV/0! error value, like in Excel.
func averageIfFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 2 || len(args) > 3 {
		return nil, extArgError("AVERAGEIF", "2 or 3", args)
	}
	_, cells, sCol, sRow, _, _, err := extRangeCells(args[0], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	crit := normalizeCriteriaText(args[1])

	var avgSheet *Worksheet
	var avgSCol, avgSRow int
	if len(args) == 3 {
		as, _, c0, r0, _, _, err := extRangeCells(args[2], ws)
		if err != nil {
			return nil, fmt.Errorf("formula: %w", err)
		}
		avgSheet, avgSCol, avgSRow = as, c0, r0
	}

	total := 0.0
	count := 0
	for _, cell := range cells {
		if !matchesCriteria(cell.Value, crit, ws) {
			continue
		}
		target := cell
		if avgSheet != nil {
			c, r, perr := parseRefStrict(cell.Ref)
			if perr != nil {
				continue
			}
			target = extCellAt(avgSheet, avgSCol+(c-sCol), avgSRow+(r-sRow))
			if target == nil {
				continue
			}
		}
		if e, ok := target.Value.(ErrorValue); ok {
			return e, nil
		}
		if f, ferr := cellToFloat(target); ferr == nil {
			total += f
			count++
		}
	}
	if count == 0 {
		return ErrDiv0, nil // Excel: no cells to average
	}
	return numericResult(total / float64(count)), nil
}

// countIfsFunc implements COUNTIFS(range1, criteria1, …).
func countIfsFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 2 {
		return nil, extArgError("COUNTIFS", "at least 2", args)
	}
	pairs, offsets, fe, err := extCritPairs(args, ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	count := 0
	for _, off := range offsets {
		if extPairsMatch(pairs, off, ws) {
			count++
		}
	}
	return float64(count), nil
}

// sumIfsFunc implements SUMIFS(sum_range, criteria_range1, criteria1, …).
// No matches yield 0, like in Excel.
func sumIfsFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 3 || len(args)%2 == 0 {
		return nil, extArgError("SUMIFS", "a sum range plus range/criteria pairs", args)
	}
	vSheet, _, vSCol, vSRow, vECol, vERow, err := extRangeCells(args[0], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	pairs, offsets, fe, err := extCritPairs(args[1:], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	if len(pairs) > 0 && (pairs[0].nRows != vERow-vSRow+1 || pairs[0].nCols != vECol-vSCol+1) {
		return ErrValue, nil // Excel: sum_range must match the criteria ranges' shape
	}
	total := 0.0
	for _, off := range offsets {
		if !extPairsMatch(pairs, off, ws) {
			continue
		}
		target := extCellAt(vSheet, vSCol+off.dc, vSRow+off.dr)
		if target == nil {
			continue
		}
		if e, ok := target.Value.(ErrorValue); ok {
			return e, nil
		}
		if f, ferr := cellToFloat(target); ferr == nil {
			total += f
		}
	}
	return total, nil
}

// averageIfsFunc implements AVERAGEIFS(average_range, criteria_range1,
// criteria1, …). No matching numeric cell is #DIV/0!, like in Excel.
func averageIfsFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 3 || len(args)%2 == 0 {
		return nil, extArgError("AVERAGEIFS", "an average range plus range/criteria pairs", args)
	}
	vSheet, _, vSCol, vSRow, vECol, vERow, err := extRangeCells(args[0], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	pairs, offsets, fe, err := extCritPairs(args[1:], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	if len(pairs) > 0 && (pairs[0].nRows != vERow-vSRow+1 || pairs[0].nCols != vECol-vSCol+1) {
		return ErrValue, nil
	}
	total := 0.0
	count := 0
	for _, off := range offsets {
		if !extPairsMatch(pairs, off, ws) {
			continue
		}
		target := extCellAt(vSheet, vSCol+off.dc, vSRow+off.dr)
		if target == nil {
			continue
		}
		if e, ok := target.Value.(ErrorValue); ok {
			return e, nil
		}
		if f, ferr := cellToFloat(target); ferr == nil {
			total += f
			count++
		}
	}
	if count == 0 {
		return ErrDiv0, nil
	}
	return numericResult(total / float64(count)), nil
}

// maxIfsFunc / minIfsFunc implement MAXIFS(max_range, criteria_range1,
// criteria1, …) and MINIFS. Non-numeric entries are ignored and no
// matching numeric entry yields 0, like in Excel.
func maxIfsFunc(args []string, ws *Worksheet) (interface{}, error) {
	return extRemoteIfs(args, ws, "MAXIFS", true)
}

func minIfsFunc(args []string, ws *Worksheet) (interface{}, error) {
	return extRemoteIfs(args, ws, "MINIFS", false)
}

func extRemoteIfs(args []string, ws *Worksheet, name string, wantMax bool) (interface{}, error) {
	if len(args) < 3 || len(args)%2 == 0 {
		return nil, extArgError(name, "a value range plus range/criteria pairs", args)
	}
	vSheet, _, vSCol, vSRow, vECol, vERow, err := extRangeCells(args[0], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	pairs, offsets, fe, err := extCritPairs(args[1:], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	if len(pairs) > 0 && (pairs[0].nRows != vERow-vSRow+1 || pairs[0].nCols != vECol-vSCol+1) {
		return ErrValue, nil
	}
	best := 0.0
	found := false
	for _, off := range offsets {
		if !extPairsMatch(pairs, off, ws) {
			continue
		}
		target := extCellAt(vSheet, vSCol+off.dc, vSRow+off.dr)
		if target == nil {
			continue
		}
		if e, ok := target.Value.(ErrorValue); ok {
			return e, nil
		}
		f, ferr := cellToFloat(target)
		if ferr != nil {
			continue
		}
		if !found || (wantMax && f > best) || (!wantMax && f < best) {
			best, found = f, true
		}
	}
	return best, nil // Excel: MAXIFS/MINIFS with no matches is 0
}

// nilIfError pairs a non-empty error value with a nil result so callers can
// return it directly.
func nilIfError(fe ErrorValue) interface{} {
	if fe == "" {
		return nil
	}
	return fe
}

// ---------------------------------------------------------------------------
// Logic functions
// ---------------------------------------------------------------------------

// ifErrorFunc implements IFERROR(value, fallback). The fallback is returned
// when value evaluates to an Excel error value or fails to evaluate at all
// (engine failures behave like #NAME?/#REF! would in Excel).
func ifErrorFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, extArgError("IFERROR", "exactly 2", args)
	}
	v, err := evaluateValue(strings.TrimSpace(args[0]), ws)
	if err == nil {
		if _, isErr := v.(ErrorValue); !isErr {
			return v, nil
		}
	}
	return evaluateValue(strings.TrimSpace(args[1]), ws)
}

// ifNaFunc implements IFNA(value, fallback). Only the #N/A error value
// triggers the fallback; every other error value propagates.
func ifNaFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, extArgError("IFNA", "exactly 2", args)
	}
	v, fe, err := extEval(args[0], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	if fe == ErrNA {
		return evaluateValue(strings.TrimSpace(args[1]), ws)
	}
	if fe != "" {
		return fe, nil
	}
	return v, nil
}

// ifsFunc implements IFS(condition1, value1, …): the value of the first
// true condition, or #N/A when no condition is true.
func ifsFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 2 || len(args)%2 != 0 {
		return nil, extArgError("IFS", "an even number of at least 2", args)
	}
	for i := 0; i+1 < len(args); i += 2 {
		cond, err := evaluateCondition(strings.TrimSpace(args[i]), ws)
		if err != nil {
			var e ErrorValue
			if errors.As(err, &e) {
				return e, nil // error conditions propagate as values
			}
			return nil, fmt.Errorf("formula: %w", err)
		}
		if cond {
			return evaluateValue(strings.TrimSpace(args[i+1]), ws)
		}
	}
	return ErrNA, nil
}

// ---------------------------------------------------------------------------
// Math functions
// ---------------------------------------------------------------------------

// intFunc implements INT(number): round down to the nearest integer.
func intFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, extArgError("INT", "exactly 1", args)
	}
	f, fe, err := extNumeric(args[0], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	return math.Floor(f), nil
}

// modFunc implements MOD(number, divisor) with Excel's sign rule: the
// result takes the sign of the divisor. Division by zero is #DIV/0!.
func modFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, extArgError("MOD", "exactly 2", args)
	}
	a, fe, err := extNumeric(args[0], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	b, fe, err := extNumeric(args[1], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	if b == 0 {
		return ErrDiv0, nil
	}
	m := math.Mod(a, b)
	if m != 0 && (m < 0) != (b < 0) {
		m += b
	}
	return numericResult(m), nil
}

// maxSumProductCells bounds the rectangle area SUMPRODUCT expands, keeping
// whole-grid ranges from allocating unbounded work.
const maxSumProductCells = 1 << 23

// sumProductFunc implements SUMPRODUCT(array1, array2, …): the sum of the
// element-wise products. Arrays must have identical dimensions (else
// #VALUE!); missing and non-numeric entries count as 0 and error entries
// propagate.
func sumProductFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 1 || extNoArgs(args) {
		return nil, extArgError("SUMPRODUCT", "at least 1", args)
	}
	type grid struct {
		vals  map[cellOffset]float64
		nRows int
		nCols int
	}
	var grids []grid
	for _, arg := range args {
		_, cells, sCol, sRow, eCol, eRow, err := extRangeCells(arg, ws)
		if err != nil {
			return nil, fmt.Errorf("formula: %w", err)
		}
		nRows, nCols := eRow-sRow+1, eCol-sCol+1
		if nRows < 0 || nCols < 0 {
			nRows, nCols = 0, 0
		}
		if nRows*nCols > maxSumProductCells {
			return nil, fmt.Errorf("formula: SUMPRODUCT range %s covers %d cells, exceeding the %d-cell limit",
				strings.TrimSpace(arg), nRows*nCols, maxSumProductCells)
		}
		if len(grids) > 0 && (grids[0].nRows != nRows || grids[0].nCols != nCols) {
			return ErrValue, nil // Excel: array dimensions must match
		}
		g := grid{vals: make(map[cellOffset]float64, len(cells)), nRows: nRows, nCols: nCols}
		for _, cell := range cells {
			c, r, perr := parseRefStrict(cell.Ref)
			if perr != nil {
				continue
			}
			if e, ok := cell.Value.(ErrorValue); ok {
				return e, nil
			}
			f, ferr := cellToFloat(cell)
			if ferr != nil {
				continue // non-numeric entries are 0
			}
			g.vals[cellOffset{dr: r - sRow, dc: c - sCol}] = f
		}
		grids = append(grids, g)
	}

	total := 0.0
	if len(grids) > 0 {
		for dr := 0; dr < grids[0].nRows; dr++ {
			for dc := 0; dc < grids[0].nCols; dc++ {
				off := cellOffset{dr: dr, dc: dc}
				product := 1.0
				for _, g := range grids {
					product *= g.vals[off] // missing entries are 0
				}
				total += product
			}
		}
	}
	return numericResult(total), nil
}

// ---------------------------------------------------------------------------
// Text functions
// ---------------------------------------------------------------------------

// trimFunc implements TRIM(text): leading/trailing spaces are removed and
// internal runs of spaces collapse to one, like Excel (only the space
// character is affected, not tabs or non-breaking spaces).
func trimFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, extArgError("TRIM", "exactly 1", args)
	}
	s, fe, err := extText(args[0], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	runes := []rune(s)
	start := 0
	for start < len(runes) && runes[start] == ' ' {
		start++
	}
	end := len(runes)
	for end > start && runes[end-1] == ' ' {
		end--
	}
	var b strings.Builder
	prevSpace := false
	for _, r := range runes[start:end] {
		if r == ' ' {
			if prevSpace {
				continue
			}
			prevSpace = true
		} else {
			prevSpace = false
		}
		b.WriteRune(r)
	}
	return b.String(), nil
}

// substituteFunc implements SUBSTITUTE(text, old_text, new_text[,
// instance_num]). instance_num is 1-based; values below 1 are #VALUE!.
// An empty old_text returns the text unchanged, like Excel.
func substituteFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) < 3 || len(args) > 4 {
		return nil, extArgError("SUBSTITUTE", "3 or 4", args)
	}
	text, fe, err := extText(args[0], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	old, fe, err := extText(args[1], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	rep, fe, err := extText(args[2], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	nth := 0
	if len(args) == 4 {
		n, fe, err := extNumeric(args[3], ws)
		if fe != "" || err != nil {
			return nilIfError(fe), err
		}
		nth = int(n) // Excel truncates fractional instance numbers
		if nth < 1 {
			return ErrValue, nil
		}
	}
	if old == "" {
		return text, nil
	}
	tr := []rune(text)
	orr := []rune(old)
	rr := []rune(rep)
	var out []rune
	occ := 0
	for i := 0; i < len(tr); {
		if i+len(orr) <= len(tr) && string(tr[i:i+len(orr)]) == old {
			occ++
			if nth == 0 || occ == nth {
				out = append(out, rr...)
				i += len(orr) // occurrences do not overlap, like Excel
				if nth != 0 {
					return string(append(out, tr[i:]...)), nil
				}
				continue
			}
		}
		out = append(out, tr[i])
		i++
	}
	return string(out), nil
}

// findFunc implements FIND(find_text, within_text[, start_num]):
// case-sensitive, 1-based, no wildcards. A miss is #VALUE!.
func findFunc(args []string, ws *Worksheet) (interface{}, error) {
	return findSearch(args, ws, "FIND", false)
}

// searchFunc implements SEARCH(find_text, within_text[, start_num]):
// case-insensitive with ?/* wildcards (~ escapes). A miss is #VALUE!.
func searchFunc(args []string, ws *Worksheet) (interface{}, error) {
	return findSearch(args, ws, "SEARCH", true)
}

func findSearch(args []string, ws *Worksheet, name string, wildcards bool) (interface{}, error) {
	if len(args) < 2 || len(args) > 3 {
		return nil, extArgError(name, "2 or 3", args)
	}
	find, fe, err := extText(args[0], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	within, fe, err := extText(args[1], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	start := 1
	if len(args) == 3 {
		f, fe, err := extNumeric(args[2], ws)
		if fe != "" || err != nil {
			return nilIfError(fe), err
		}
		start = int(f)
	}
	if start < 1 {
		return ErrValue, nil
	}

	if wildcards {
		text := []rune(strings.ToUpper(within))
		if start-1 > len(text) {
			return ErrValue, nil
		}
		if find == "" {
			return float64(start), nil // Excel: an empty find text returns start
		}
		tokens := compileWildcard(strings.ToUpper(find))
		for i := start - 1; i <= len(text); i++ {
			if _, ok := matchWildcardPrefix(tokens, text[i:]); ok {
				return float64(i + 1), nil
			}
		}
		return ErrValue, nil
	}

	findRunes := []rune(find)
	text := []rune(within)
	if start-1 > len(text) {
		return ErrValue, nil
	}
	if len(findRunes) == 0 {
		return float64(start), nil
	}
	for i := start - 1; i+len(findRunes) <= len(text); i++ {
		match := true
		for j, r := range findRunes {
			if text[i+j] != r {
				match = false
				break
			}
		}
		if match {
			return float64(i + 1), nil
		}
	}
	return ErrValue, nil
}

// matchWildcardPrefix reports whether tokens match a prefix of text and how
// many runes they consume. It mirrors matchWildcard but is anchored at the
// start of text and does not require the whole of text to be consumed.
func matchWildcardPrefix(tokens []wildcardToken, text []rune) (int, bool) {
	ti, pi := 0, 0
	starTok, starText := -1, 0
	for {
		if pi >= len(tokens) {
			return ti, true // pattern consumed: text[:ti] is the match
		}
		if tokens[pi].any {
			starTok, starText = pi, ti
			pi++
			continue
		}
		if ti < len(text) && (tokens[pi].anyOne || tokens[pi].r == text[ti]) {
			pi++
			ti++
			continue
		}
		// Mismatch (or the text ran out): consume one more rune with the
		// most recent '*' and retry from just after it.
		if starTok < 0 {
			return 0, false
		}
		starText++
		if starText > len(text) {
			return 0, false
		}
		ti, pi = starText, starTok+1
	}
}

// reptFunc implements REPT(text, number): a negative count or a result
// longer than Excel's 32767-character cell limit is #VALUE!; fractional
// counts truncate.
func reptFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, extArgError("REPT", "exactly 2", args)
	}
	text, fe, err := extText(args[0], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	n, fe, err := extNumeric(args[1], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	if n < 0 {
		return ErrValue, nil
	}
	if text == "" || n == 0 {
		return "", nil
	}
	if n > 32767 {
		// With at least one rune per repetition the result can never fit
		// Excel's per-cell text limit (and int(n) stays overflow-free).
		return ErrValue, nil
	}
	count := int(n)
	if utf8.RuneCountInString(text)*count > 32767 {
		return ErrValue, nil // Excel: result exceeds the cell text limit
	}
	return strings.Repeat(text, count), nil
}

// valueFunc implements VALUE(text): parse text as a number, accepting a
// leading currency symbol, thousands separators, a trailing percent sign
// and surrounding blanks. Anything unparseable is #VALUE!, like Excel.
func valueFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 1 {
		return nil, extArgError("VALUE", "exactly 1", args)
	}
	v, fe, err := extEval(args[0], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	switch val := v.(type) {
	case bool:
		return ErrValue, nil // Excel: VALUE(TRUE) is #VALUE!
	case string:
		s := strings.TrimSpace(val)
		neg := false
		if strings.HasPrefix(s, "-") {
			neg, s = true, strings.TrimSpace(s[1:])
		} else if strings.HasPrefix(s, "+") {
			s = strings.TrimSpace(s[1:])
		}
		s = strings.TrimPrefix(s, "$")
		s = strings.ReplaceAll(s, ",", "")
		percent := false
		if strings.HasSuffix(s, "%") {
			percent = true
			s = strings.TrimSpace(strings.TrimSuffix(s, "%"))
		}
		if neg {
			s = "-" + s
		}
		f, perr := strconv.ParseFloat(s, 64)
		if perr != nil || s == "" || s == "-" {
			return ErrValue, nil
		}
		if percent {
			f /= 100
		}
		return numericResult(f), nil
	default:
		if f, ok := toFloat64(v); ok {
			return f, nil // numbers pass through, like Excel
		}
		return ErrValue, nil
	}
}

// exactFunc implements EXACT(text1, text2): a case-sensitive comparison of
// the text-coerced arguments.
func exactFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, extArgError("EXACT", "exactly 2", args)
	}
	a, fe, err := extText(args[0], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	b, fe, err := extText(args[1], ws)
	if fe != "" || err != nil {
		return nilIfError(fe), err
	}
	return a == b, nil
}

// ---------------------------------------------------------------------------
// Date and time functions (1900 serial system)
// ---------------------------------------------------------------------------

// dateFunc implements DATE(year, month, day). Out-of-range months and days
// normalize like Excel (DATE(2020,13,1) is 2021-01-01, DATE(2020,1,0) is
// 2019-12-31); years 0..1899 have 1900 added. Results outside the 1900
// date system (serial 1..2958465) are #NUM!.
func dateFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 3 {
		return nil, extArgError("DATE", "exactly 3", args)
	}
	var parts [3]int
	for i := 0; i < 3; i++ {
		f, fe, err := extNumeric(args[i], ws)
		if fe != "" || err != nil {
			return nilIfError(fe), err
		}
		if f > 1e15 || f < -1e15 {
			return ErrNum, nil // beyond any normalizable calendar value
		}
		parts[i] = int(f) // Excel truncates fractional components
	}
	year, month, day := parts[0], parts[1], parts[2]
	if year < 0 || year > 9999 {
		return ErrNum, nil
	}
	if year < 1900 {
		year += 1900 // Excel maps 0..1899 into 1900..3699
	}
	t := time.Date(year, time.Month(month), day, 0, 0, 0, 0, time.UTC)
	serial := daysSinceEpoch(t.Year(), t.Month(), t.Day())
	if serial < 1 || serial > maxExcelSerial {
		return ErrNum, nil // outside the 1900 date system
	}
	return float64(serial), nil
}

// extSerialTime converts an argument to a time through SerialToTime.
// Serials the 1900 system cannot represent (including the ambiguous range
// below 61, per this library's documented convention) are the #NUM! error
// value, reported through fe.
func extSerialTime(arg string, ws *Worksheet) (time.Time, ErrorValue, error) {
	f, fe, err := extNumeric(arg, ws)
	if fe != "" || err != nil {
		return time.Time{}, fe, err
	}
	return extSerialTimeFromFloat(f)
}

// extSerialTimeFromFloat is extSerialTime for an already-coerced serial.
func extSerialTimeFromFloat(f float64) (time.Time, ErrorValue, error) {
	t, terr := SerialToTime(f)
	if terr != nil {
		return time.Time{}, ErrNum, nil
	}
	return t, "", nil
}

func yearFunc(args []string, ws *Worksheet) (interface{}, error) {
	return datePartFunc(args, ws, "YEAR", func(t time.Time) float64 { return float64(t.Year()) })
}

func monthFunc(args []string, ws *Worksheet) (interface{}, error) {
	return datePartFunc(args, ws, "MONTH", func(t time.Time) float64 { return float64(t.Month()) })
}

func dayFunc(args []string, ws *Worksheet) (interface{}, error) {
	return datePartFunc(args, ws, "DAY", func(t time.Time) float64 { return float64(t.Day()) })
}

func hourFunc(args []string, ws *Worksheet) (interface{}, error) {
	return datePartFunc(args, ws, "HOUR", func(t time.Time) float64 { return float64(t.Hour()) })
}

func minuteFunc(args []string, ws *Worksheet) (interface{}, error) {
	return datePartFunc(args, ws, "MINUTE", func(t time.Time) float64 { return float64(t.Minute()) })
}

func secondFunc(args []string, ws *Worksheet) (interface{}, error) {
	return datePartFunc(args, ws, "SECOND", func(t time.Time) float64 { return float64(t.Second()) })
}

// datePartFunc extracts one calendar/clock field from a serial argument.
func datePartFunc(args []string, ws *Worksheet, name string, part func(time.Time) float64) (interface{}, error) {
	if len(args) != 1 {
		return nil, extArgError(name, "exactly 1", args)
	}
	t, fe, err := extSerialTime(args[0], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	if fe != "" {
		return fe, nil
	}
	return part(t), nil
}

// todayFunc implements TODAY(): the serial of the current date. The wall
// clock is used UTC-neutrally, consistent with TimeToSerial.
func todayFunc(args []string, ws *Worksheet) (interface{}, error) {
	if !extNoArgs(args) {
		return nil, extArgError("TODAY", "no", args)
	}
	serial, err := TimeToSerial(time.Now())
	if err != nil {
		return ErrNum, nil
	}
	return math.Floor(serial), nil
}

// nowFunc implements NOW(): the serial of the current date and time.
func nowFunc(args []string, ws *Worksheet) (interface{}, error) {
	if !extNoArgs(args) {
		return nil, extArgError("NOW", "no", args)
	}
	serial, err := TimeToSerial(time.Now())
	if err != nil {
		return ErrNum, nil
	}
	return serial, nil
}

// ---------------------------------------------------------------------------
// TEXT
// ---------------------------------------------------------------------------

// textFunc implements TEXT(value, format_code) for a fixed set of format
// codes (see the switch below). Codes compare case-insensitively. Rounding
// is half away from zero on the 15-significant-digit decimal form, reusing
// roundExcel. Unsupported codes are rejected with a *FormulaError — a
// documented limitation of this engine.
func textFunc(args []string, ws *Worksheet) (interface{}, error) {
	if len(args) != 2 {
		return nil, extArgError("TEXT", "exactly 2", args)
	}
	v, fe, err := extEval(args[0], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	if fe != "" {
		return fe, nil
	}
	codeVal, fe, err := extEval(args[1], ws)
	if err != nil {
		return nil, fmt.Errorf("formula: %w", err)
	}
	if fe != "" {
		return fe, nil
	}
	code := strings.TrimSpace(cellToString(codeVal))

	f, ok := toFloat64(v)
	if !ok {
		return ErrValue, nil // Excel: TEXT of non-numeric text is #VALUE!
	}
	if math.IsNaN(f) || math.IsInf(f, 0) {
		return ErrNum, nil
	}

	switch {
	case strings.EqualFold(code, "General"):
		return formatFormulaNumber(f), nil
	case strings.EqualFold(code, "0"):
		return textFixed(f, 0, false, "")
	case strings.EqualFold(code, "0.0"):
		return textFixed(f, 1, false, "")
	case strings.EqualFold(code, "0.00"):
		return textFixed(f, 2, false, "")
	case strings.EqualFold(code, "#,##0"):
		return textFixed(f, 0, true, "")
	case strings.EqualFold(code, "#,##0.00"):
		return textFixed(f, 2, true, "")
	case strings.EqualFold(code, "0%"):
		return textFixed(f*100, 0, false, "%")
	case strings.EqualFold(code, "0.00%"):
		return textFixed(f*100, 2, false, "%")
	case strings.EqualFold(code, "$#,##0"):
		return textMoney(f, 0)
	case strings.EqualFold(code, "$#,##0.00"):
		return textMoney(f, 2)
	}

	// Elapsed-time code: pure arithmetic on the serial, no calendar
	// conversion (serials below 61 are valid elapsed times).
	if strings.EqualFold(code, "[h]:mm:ss") {
		if f < 0 || f >= float64(maxExcelSerial)+1 {
			return ErrNum, nil
		}
		total := int64(math.Round(f * 86400))
		return fmt.Sprintf("%d:%02d:%02d", total/3600, total%3600/60, total%60), nil
	}

	switch {
	case strings.EqualFold(code, "yyyy-mm-dd"),
		strings.EqualFold(code, "mm-dd-yy"),
		strings.EqualFold(code, "h:mm AM/PM"),
		strings.EqualFold(code, "h:mm"),
		strings.EqualFold(code, "mm:ss"):
	default:
		return nil, &FormulaError{
			Formula: "TEXT",
			Reason: fmt.Sprintf("unsupported TEXT format code %q (supported: General, 0, 0.0, 0.00, #,##0, "+
				"#,##0.00, 0%%, 0.00%%, $#,##0, $#,##0.00, yyyy-mm-dd, mm-dd-yy, h:mm AM/PM, h:mm, mm:ss, [h]:mm:ss)", code),
		}
	}

	t, dateFE, _ := extSerialTimeFromFloat(f)
	if dateFE != "" {
		return dateFE, nil
	}
	switch {
	case strings.EqualFold(code, "yyyy-mm-dd"):
		return t.Format("2006-01-02"), nil
	case strings.EqualFold(code, "mm-dd-yy"):
		return t.Format("01-02-06"), nil
	case strings.EqualFold(code, "h:mm AM/PM"):
		h := t.Hour() % 12
		if h == 0 {
			h = 12
		}
		suffix := "AM"
		if t.Hour() >= 12 {
			suffix = "PM"
		}
		return fmt.Sprintf("%d:%02d %s", h, t.Minute(), suffix), nil
	case strings.EqualFold(code, "h:mm"):
		return fmt.Sprintf("%d:%02d", t.Hour(), t.Minute()), nil
	default: // "mm:ss"
		return fmt.Sprintf("%02d:%02d", t.Minute(), t.Second()), nil
	}
}

// textFixed renders f with exactly dec decimals, half away from zero,
// optional thousands separators, and a suffix. A negative value that
// rounds to zero keeps its sign ("-0"), like Excel.
func textFixed(f float64, dec int, comma bool, suffix string) (interface{}, error) {
	r := roundExcel(f, dec)
	if e, ok := r.(ErrorValue); ok {
		return e, nil
	}
	rf := r.(float64)
	if rf == 0 && f < 0 {
		rf = math.Copysign(0, -1)
	}
	s := strconv.FormatFloat(rf, 'f', dec, 64)
	if comma {
		s = insertThousands(s)
	}
	return s + suffix, nil
}

// textMoney renders the $#,##0 family: the minus sign precedes the currency
// symbol ("-$1,234"), matching Excel's default negative rendering.
func textMoney(f float64, dec int) (interface{}, error) {
	sign := ""
	a := f
	if a < 0 {
		sign, a = "-", -a
	}
	r := roundExcel(a, dec)
	if e, ok := r.(ErrorValue); ok {
		return e, nil
	}
	rf := r.(float64)
	if rf == 0 && f < 0 {
		rf = math.Copysign(0, -1)
		sign = ""
	}
	s := insertThousands(strconv.FormatFloat(rf, 'f', dec, 64))
	if strings.HasPrefix(s, "-") {
		// Copysign path already produced the sign; strip and hoist it.
		return "-" + sign + "$" + s[1:], nil
	}
	return sign + "$" + s, nil
}

// insertThousands groups the integer part of a formatted number in threes.
func insertThousands(s string) string {
	neg := strings.HasPrefix(s, "-")
	if neg {
		s = s[1:]
	}
	intPart, fracPart := s, ""
	if dot := strings.IndexByte(s, '.'); dot >= 0 {
		intPart, fracPart = s[:dot], s[dot:]
	}
	var b strings.Builder
	lead := len(intPart) % 3
	if lead > 0 {
		b.WriteString(intPart[:lead])
	}
	for i := lead; i < len(intPart); i += 3 {
		if b.Len() > 0 {
			b.WriteByte(',')
		}
		b.WriteString(intPart[i : i+3])
	}
	out := b.String() + fracPart
	if neg {
		return "-" + out
	}
	return out
}
