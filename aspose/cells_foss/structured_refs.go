package cells_foss

import (
	"fmt"
	"strconv"
	"strings"
)

// ---------------------------------------------------------------------------
// Table structured references (minimum viable subset)
//
// Supported forms (table names are workbook-scoped and case-insensitive,
// column names match case-insensitively):
//
//	TableName[Column]                     data body cells of the column
//	TableName[[#Headers],[Column]]        the single header cell
//	TableName[[#Data],[Column]]           same as TableName[Column]
//	TableName[[#All],[Column]]            header + data (+ totals) cells
//	TableName[#All] / [#Headers] / [#Data] / [#Totals]
//	                                      whole-row sections, all columns
//
// Section combinations like [[#Headers],[#Data],[Column]] are accepted.
// Inside bracketed items a single quote escapes the next character, which
// covers column names containing '[', ']' or '#'. Totals rows come from
// Table.TotalsRowCount; [[#Totals],[Column]] on a table without one is an
// error. Structured references resolve everywhere a range does: SUM,
// COUNTIF(S), VLOOKUP, CONCAT, arithmetic on single-cell results.
// ---------------------------------------------------------------------------

// structuredRef is the parsed form of a table structured reference.
type structuredRef struct {
	table    string
	sections []string // upper-cased, without '#': "ALL", "DATA", "HEADERS", "TOTALS"
	column   string   // column name with escapes resolved; "" when absent
}

// structRefCells is a resolved structured reference: the existing cells it
// covers plus the geometry needed to align them with other ranges.
type structRefCells struct {
	sheet *Worksheet
	cells []*Cell // existing cells only, column-major like rangeCells
	sCol  int     // zero-based inclusive column bounds
	eCol  int
	rows  []int // selected 1-based rows, ascending
}

// parseStructuredRef reports whether s is a table structured reference and
// parses it. The check is purely syntactic — no table lookup happens here.
func parseStructuredRef(s string) (structuredRef, bool) {
	s = strings.TrimSpace(s)
	open := strings.IndexByte(s, '[')
	if open <= 0 || !strings.HasSuffix(s, "]") {
		return structuredRef{}, false
	}
	name := s[:open]
	if !isTableNamePattern(name) {
		return structuredRef{}, false
	}
	// The opening bracket must match the final character.
	if end, ok := matchBracketEnd(s, open); !ok || end != len(s) {
		return structuredRef{}, false
	}
	inner := s[open+1 : len(s)-1]
	if inner == "" {
		return structuredRef{}, false
	}

	ref := structuredRef{table: name}
	if inner[0] == '[' {
		// Bracketed-item form: [#Section] and/or [Column], comma-separated.
		for pos := 0; pos < len(inner); {
			if inner[pos] == ',' {
				pos++
				continue
			}
			if inner[pos] != '[' {
				return structuredRef{}, false
			}
			end, ok := matchBracketEnd(inner, pos)
			if !ok {
				return structuredRef{}, false
			}
			item := unescapeStructuredRefName(inner[pos+1 : end-1])
			if strings.HasPrefix(item, "#") {
				ref.sections = append(ref.sections, strings.ToUpper(item[1:]))
			} else {
				if ref.column != "" {
					return structuredRef{}, false // two column items
				}
				ref.column = item
			}
			pos = end
		}
		if len(ref.sections) == 0 && ref.column == "" {
			return structuredRef{}, false
		}
		return ref, true
	}

	// Unbracketed single item: either a column name or a #Section.
	item := unescapeStructuredRefName(inner)
	if strings.HasPrefix(item, "#") {
		ref.sections = append(ref.sections, strings.ToUpper(item[1:]))
		return ref, true
	}
	if item == "" {
		return structuredRef{}, false
	}
	ref.column = item
	return ref, true
}

// isTableNamePattern reports whether s is a valid Excel table name shape:
// letters, digits and underscores, starting with a letter or underscore.
func isTableNamePattern(s string) bool {
	if s == "" {
		return false
	}
	for i := 0; i < len(s); i++ {
		c := s[i]
		switch {
		case isASCIILetter(c), c == '_':
		case isASCIIDigit(c):
			if i == 0 {
				return false
			}
		default:
			return false
		}
	}
	return true
}

// matchBracketEnd returns the index just past the ']' matching the '[' at
// open. A single quote escapes the character that follows it, so '], '[ and
// '# inside column names do not terminate the item.
func matchBracketEnd(s string, open int) (int, bool) {
	depth := 0
	for i := open; i < len(s); i++ {
		switch s[i] {
		case '\'':
			i++ // escaped character
		case '[':
			depth++
		case ']':
			depth--
			if depth == 0 {
				return i + 1, true
			}
		}
	}
	return 0, false
}

// unescapeStructuredRefName removes the ' escapes Excel uses for the
// special characters inside a structured-reference item.
func unescapeStructuredRefName(s string) string {
	if !strings.Contains(s, "'") {
		return s
	}
	var b strings.Builder
	for i := 0; i < len(s); i++ {
		if s[i] == '\'' && i+1 < len(s) {
			i++
		}
		b.WriteByte(s[i])
	}
	return b.String()
}

// resolveStructuredRefArg parses and resolves arg when it is a table
// structured reference. isRef is false when arg is not structured-reference
// syntax at all; when isRef is true and err is nil the reference resolved
// against the workbook ws belongs to. Unknown tables and columns, missing
// header/totals rows, and worksheets without a workbook are *FormulaError
// candidates reported through err (wrapped by the public entry points).
func resolveStructuredRefArg(arg string, ws *Worksheet) (res *structRefCells, isRef bool, err error) {
	ref, ok := parseStructuredRef(arg)
	if !ok {
		return nil, false, nil
	}
	if ws == nil {
		return nil, true, fmt.Errorf("formula: table reference %s requires a worksheet", strings.TrimSpace(arg))
	}
	wb := ws.workbook()
	if wb == nil {
		return nil, true, fmt.Errorf("formula: table reference %s requires a worksheet attached to a Workbook", strings.TrimSpace(arg))
	}

	var table *Table
	var sheet *Worksheet
	for _, s := range wb.Worksheets {
		for _, t := range s.Tables {
			if strings.EqualFold(t.Name, ref.table) {
				table, sheet = t, s
				break
			}
		}
		if table != nil {
			break
		}
	}
	if table == nil {
		return nil, true, fmt.Errorf("formula: unknown table %q in reference %s", ref.table, strings.TrimSpace(arg))
	}

	col1, row1, col2, row2, err := parseA1Range(table.Range)
	if err != nil {
		return nil, true, fmt.Errorf("formula: table %q has invalid range %q", table.Name, table.Range)
	}

	rows, err := structRefRows(ref, table, row1, row2)
	if err != nil {
		return nil, true, err
	}

	sCol, eCol := col1, col2 // 1-based for now
	if ref.column != "" {
		idx, err := tableColumnIndex(table, sheet, ref.column, row1, col1, col2-col1+1)
		if err != nil {
			return nil, true, err
		}
		sCol, eCol = col1+idx, col1+idx
	}

	// Collect the existing cells of the selected rows/columns. An empty
	// selection (e.g. a data-body reference on a table with no data rows)
	// resolves to no cells rather than an error.
	var cells []*Cell
	if len(rows) > 0 {
		minRow, maxRow := rows[0], rows[len(rows)-1]
		for _, c := range rangeCells(sheet, sCol-1, minRow, eCol-1, maxRow) {
			_, r, err := parseRefStrict(c.Ref)
			if err != nil {
				continue
			}
			if structRefRowSelected(rows, r, minRow, maxRow) {
				cells = append(cells, c)
			}
		}
	}

	return &structRefCells{
		sheet: sheet,
		cells: cells,
		sCol:  sCol - 1,
		eCol:  eCol - 1,
		rows:  rows,
	}, true, nil
}

// structRefRowSelected reports whether row is one of the selected rows. The
// bounds shortcut keeps the common contiguous case O(1).
func structRefRowSelected(rows []int, row, minRow, maxRow int) bool {
	if len(rows) == maxRow-minRow+1 {
		return true // contiguous span: rangeCells bounds already filtered
	}
	for _, r := range rows {
		if r == row {
			return true
		}
	}
	return false
}

// structRefRows returns the ascending 1-based row numbers a structured
// reference selects from the table body row1..row2.
func structRefRows(ref structuredRef, table *Table, row1, row2 int) ([]int, error) {
	headerRow := 0
	dataStart, dataEnd := row1, row2
	if table.HasHeaderRow {
		headerRow = row1
		dataStart = row1 + 1
	}
	totalsStart, totalsEnd := 0, 0
	if table.TotalsRowCount > 0 {
		totalsEnd = row2
		totalsStart = row2 - table.TotalsRowCount + 1
		if totalsStart > dataEnd {
			totalsStart = dataEnd + 1
		}
		dataEnd = totalsStart - 1
	}

	all, headers, data, totals := false, false, false, false
	for _, sec := range ref.sections {
		switch sec {
		case "ALL":
			all = true
		case "HEADERS":
			headers = true
		case "DATA":
			data = true
		case "TOTALS":
			totals = true
		default:
			return nil, fmt.Errorf("formula: unknown table section %q in reference for table %q", sec, table.Name)
		}
	}
	explicit := len(ref.sections) > 0
	if !explicit {
		data = true // TableName[Column] addresses the data body
	}

	// #All means "whatever the table has": missing header or totals rows
	// are skipped, while an explicit [#Headers]/[#Totals] section is an
	// error when the table does not have that row (Excel yields #REF!).
	var rows []int
	if all || headers {
		if headerRow != 0 {
			rows = append(rows, headerRow)
		} else if explicit && !all {
			return nil, fmt.Errorf("formula: table %q has no header row", table.Name)
		}
	}
	if all || data {
		for r := dataStart; r <= dataEnd; r++ {
			rows = append(rows, r)
		}
	}
	if all || totals {
		if totalsEnd != 0 {
			for r := totalsStart; r <= totalsEnd; r++ {
				rows = append(rows, r)
			}
		} else if explicit && !all {
			return nil, fmt.Errorf("formula: table %q has no totals row", table.Name)
		}
	}
	return rows, nil
}

// tableColumnIndex returns the zero-based index of the named column. Names
// come from Table.Columns when populated, else from the header-row cell
// text, else from Excel's positional defaults ("Column1", "Column2", …).
// Matching is case-insensitive.
func tableColumnIndex(table *Table, sheet *Worksheet, name string, headerRow, col1, nCols int) (int, error) {
	names := make([]string, nCols)
	if len(table.Columns) == nCols {
		copy(names, table.Columns)
	} else if table.HasHeaderRow {
		for i := 0; i < nCols; i++ {
			ref := numToCol(col1-1+i) + strconv.Itoa(headerRow)
			if cell, err := sheet.Cells().Get(ref); err == nil {
				names[i] = strings.TrimSpace(cell.AsString())
			}
		}
	}
	for i := 0; i < nCols; i++ {
		if names[i] == "" {
			names[i] = fmt.Sprintf("Column%d", i+1)
		}
		if strings.EqualFold(names[i], name) {
			return i, nil
		}
	}
	return 0, fmt.Errorf("formula: unknown column %q in table %q", name, table.Name)
}

// structRefValue reduces a resolved structured reference to a scalar for
// expression contexts: exactly one cell yields its value, no cells is a
// missing-cell error, and several cells have no scalar meaning — the same
// restriction plain ranges carry in arithmetic contexts.
func structRefValue(sr *structRefCells, ref string) (interface{}, error) {
	switch len(sr.cells) {
	case 1:
		return sr.cells[0].Value, nil
	case 0:
		return nil, &CellNotFoundError{Ref: ref}
	}
	return nil, fmt.Errorf("formula: table reference %s yields multiple cells and is not supported in this context", ref)
}

// resolveRangeBoundsArg resolves a range argument — a plain A1 range
// ("A1:B2", optionally sheet-qualified) or a structured reference — into
// the target worksheet and inclusive zero-based column / 1-based row
// bounds of the full rectangle.
func resolveRangeBoundsArg(arg string, ws *Worksheet) (target *Worksheet, sCol, sRow, eCol, eRow int, err error) {
	arg = strings.TrimSpace(arg)
	if sr, isRef, err := resolveStructuredRefArg(arg, ws); isRef {
		if err != nil {
			return nil, 0, 0, 0, 0, err
		}
		if len(sr.rows) == 0 {
			// Empty selection: an inverted row span yields no cells.
			return sr.sheet, sr.sCol, 1, sr.eCol, 0, nil
		}
		return sr.sheet, sr.sCol, sr.rows[0], sr.eCol, sr.rows[len(sr.rows)-1], nil
	}
	target, rest, err := resolveSheetRef(arg, ws)
	if err != nil {
		return nil, 0, 0, 0, 0, err
	}
	sCol, sRow, eCol, eRow, err = rangeBounds(rest)
	if err != nil {
		return nil, 0, 0, 0, 0, err
	}
	return target, sCol, sRow, eCol, eRow, nil
}
