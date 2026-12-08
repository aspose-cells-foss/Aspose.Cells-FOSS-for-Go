package cells_foss

import "fmt"

// Table represents a structured range of data (a "table" in Excel terminology)
// with optional header row and built-in auto-filter.
type Table struct {
	// Name is the internal table name (e.g. "Table1").  It must be unique
	// within the worksheet and is automatically assigned by AddTable.
	Name string

	// Range is the A1-style reference that defines the table area,
	// e.g. "A1:D10".  The first row is treated as a header when
	// HasHeaderRow is true.
	Range string

	// HasHeaderRow controls whether the first row of the table is formatted
	// as a header row with auto-filter dropdowns.
	HasHeaderRow bool

	// StyleName is the name of the built-in table style to apply
	// (e.g. "TableStyleMedium9").  Excel ships with many predefined styles;
	// an empty string means the default style.
	StyleName string

	// Columns holds one name per table column, as loaded from (or saved to)
	// the tableColumns block. When the table has a header row the saver
	// prefers the actual header cell text — Excel requires column names to
	// match the header row — and Columns serves header-less tables or acts
	// as the fallback when header cells are empty or duplicated.
	Columns []string

	// TotalsRowCount mirrors the totalsRowCount attribute (0 = no totals
	// row) and round-trips through save/load.
	TotalsRowCount int
}

// NewTable creates a Table value initialised with sensible defaults.
// The caller should use Worksheet.AddTable() to attach the table to a sheet.
func NewTable(name, rangeRef string) *Table {
	return &Table{
		Name:         name,
		Range:        rangeRef,
		HasHeaderRow: true,
		StyleName:    "TableStyleMedium9",
	}
}

// AddTable creates a new Table covering the given range, assigns it a unique
// auto-generated name ("Table1", "Table2", …), appends it to the worksheet,
// and returns it for further configuration. Table names must be unique
// across the whole workbook, so numbering skips names already used on other
// sheets.
//
// The range is normalized to canonical A1 form. nil is returned — and no
// table is added — when the range is malformed, lies outside the sheet
// area, or overlaps an existing table on this sheet (Excel rejects
// overlapping tables).
func (ws *Worksheet) AddTable(ref string) *Table {
	c1, r1, c2, r2, err := parseA1Range(ref)
	if err != nil {
		return nil
	}
	norm := rangeRef(c1, r1, c2, r2)
	for _, existing := range ws.Tables {
		if ec1, er1, ec2, er2, err := parseA1Range(existing.Range); err == nil {
			if c1 <= ec2 && ec1 <= c2 && r1 <= er2 && er1 <= r2 {
				return nil // overlaps an existing table
			}
		}
	}
	t := NewTable(ws.nextTableName(), norm)
	ws.Tables = append(ws.Tables, t)
	ws.Modified = true
	if ws.cells != nil && ws.cells.wb != nil {
		ws.cells.wb.Modified = true
	}
	return t
}

// nextTableName returns the first "TableN" name not already used by any
// table in the workbook. Excel requires table names to be unique workbook-
// wide, so per-sheet numbering would collide in multi-sheet workbooks.
func (ws *Worksheet) nextTableName() string {
	used := make(map[string]bool)
	sheets := []*Worksheet{ws}
	if ws.cells != nil && ws.cells.wb != nil {
		sheets = ws.cells.wb.Worksheets
	}
	for _, s := range sheets {
		for _, t := range s.Tables {
			used[t.Name] = true
		}
	}
	for n := 1; ; n++ {
		name := fmt.Sprintf("Table%d", n)
		if !used[name] {
			return name
		}
	}
}

// GetTable returns the Table with the given name, or nil when no match is found.
func (ws *Worksheet) GetTable(name string) *Table {
	for _, t := range ws.Tables {
		if t.Name == name {
			return t
		}
	}
	return nil
}
