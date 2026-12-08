package cells_foss

import (
	"strconv"
	"strings"
)

// Cells is a collection of Cell values indexed by A1-style string references
// (e.g. "A1", "B2", "Z100"). It is the primary API for reading and writing
// cell data within a worksheet.
type Cells struct {
	cells map[string]*Cell

	// wb is a back-reference to the owning Workbook, used to mark the
	// workbook as modified when cell data changes.
	wb *Workbook

	// ws is a back-reference to the owning Worksheet, used to mark the
	// sheet as modified when cell data changes (per-sheet tracking).
	ws *Worksheet
}

// setParent wires the back-reference to the owning Workbook so that
// mutations (Set, Remove) can automatically flag the workbook as modified.
func (c *Cells) setParent(wb *Workbook) {
	c.wb = wb
}

// setWorksheet wires the back-reference to the owning Worksheet so that
// mutations can flag the sheet as modified (per-sheet tracking).
func (c *Cells) setWorksheet(ws *Worksheet) {
	c.ws = ws
}

// normalizeCellRef canonicalizes an A1-style reference: surrounding space
// and "$" anchors are stripped and column letters are upper-cased, so
// "$b$2", "b2" and "B2" all address the same cell. Malformed references and
// references outside the sheet area (A1:XFD1048576) are rejected with an
// *InvalidRefError — writing them verbatim would produce schema-invalid
// sheet XML that Excel rejects.
func normalizeCellRef(ref string) (string, error) {
	col, row, ok := parseA1CellRef(strings.TrimSpace(ref))
	if !ok {
		return "", &InvalidRefError{Ref: ref}
	}
	col = strings.ToUpper(col)
	// colToNum is zero-based: "XFD" → 16383.
	if row > maxRowCount || colToNum(col) >= maxColCount {
		return "", &InvalidRefError{Ref: ref}
	}
	return col + strconv.Itoa(row), nil
}

// Get returns the Cell at the given A1 reference. An error is returned when
// no cell exists at that reference (CellNotFoundError) or the reference is
// malformed (InvalidRefError).
func (c *Cells) Get(ref string) (*Cell, error) {
	norm, err := normalizeCellRef(ref)
	if err != nil {
		return nil, err
	}
	if c.cells == nil {
		return nil, &CellNotFoundError{Ref: ref}
	}
	cell, ok := c.cells[norm]
	if !ok {
		return nil, &CellNotFoundError{Ref: ref}
	}
	return cell, nil
}

// Set stores a value at the given A1 reference. If a cell already exists at
// ref its Value is updated; otherwise a new Cell is created with its Ref
// field set to the canonical form of ref. An *InvalidRefError is returned
// for malformed references.
//
// Every call to Set marks the owning Workbook as modified so that subsequent
// calls to Save will regenerate (rather than reuse cached) XML.
func (c *Cells) Set(ref string, value interface{}) error {
	norm, err := normalizeCellRef(ref)
	if err != nil {
		return err
	}
	if c.cells == nil {
		c.cells = make(map[string]*Cell)
	}
	if c.wb != nil {
		c.wb.Modified = true
	}
	if c.ws != nil {
		c.ws.Modified = true
	}
	if cell, ok := c.cells[norm]; ok {
		cell.Value = value
		return nil
	}
	c.cells[norm] = &Cell{Ref: norm, Value: value, cells: c}
	return nil
}

// Remove deletes the cell at the given A1 reference. An error is returned
// when no cell exists at that reference (CellNotFoundError) or the
// reference is malformed (InvalidRefError).
//
// A successful removal marks the owning Workbook as modified.
func (c *Cells) Remove(ref string) error {
	norm, err := normalizeCellRef(ref)
	if err != nil {
		return err
	}
	if c.cells == nil {
		return &CellNotFoundError{Ref: ref}
	}
	if _, ok := c.cells[norm]; !ok {
		return &CellNotFoundError{Ref: ref}
	}
	delete(c.cells, norm)
	if c.wb != nil {
		c.wb.Modified = true
	}
	if c.ws != nil {
		c.ws.Modified = true
	}
	return nil
}

// All returns the underlying map of all cells keyed by A1 reference.
// Callers may safely range over the returned map.
func (c *Cells) All() map[string]*Cell {
	if c.cells == nil {
		return make(map[string]*Cell)
	}
	return c.cells
}
