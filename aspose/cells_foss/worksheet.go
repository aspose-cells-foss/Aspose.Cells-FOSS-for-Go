package cells_foss

import (
	"fmt"
	"strings"
	"unicode/utf8"
)

// Worksheet represents a single sheet within a workbook. It holds the sheet
// metadata (name and positional index) together with the collection of cells
// and data validations that make up the sheet content.
type Worksheet struct {
	Name  string
	Index int

	// Modified is set to true when this sheet's content changes (cells,
	// data validations, tables, pictures). The saver uses this flag to
	// decide whether to regenerate this sheet's XML or reuse its cached
	// sourceXML.
	Modified bool

	// cells holds the cell collection for this worksheet. Use the Cells()
	// accessor to obtain the *Cells value.
	cells *Cells

	// DataValidations holds the data-validation rules applied to this sheet.
	DataValidations []*DataValidation

	// Tables holds the structured tables defined on this worksheet.
	Tables []*Table

	// Pictures holds the images embedded on this worksheet.
	Pictures []*Picture

	// ConditionalFormattings holds the conditional formatting rules applied
	// to this worksheet.
	ConditionalFormattings []*ConditionalFormatting

	// Charts holds the charts embedded on this worksheet.
	Charts []*Chart

	// PivotTables holds the pivot tables defined on this worksheet.
	PivotTables []*PivotTable

	// MergedCells holds merged cell ranges in normalized A1 form
	// ("A1:B2"). Use AddMergedCells / RemoveMergedCells to maintain it.
	MergedCells []string

	// ColumnWidths maps column letters ("A") to widths in Excel character
	// units. SetColumnWidth maintains it.
	ColumnWidths map[string]float64

	// RowHeights maps 1-based row numbers to heights in points.
	// SetRowHeight maintains it.
	RowHeights map[int]float64

	// HiddenRows maps 1-based row numbers to their hidden state.
	// SetRowHidden maintains it.
	HiddenRows map[int]bool

	// RowOutline maps 1-based row numbers to outline levels (1-7) for
	// grouping. SetRowOutlineLevel maintains it.
	RowOutline map[int]int

	// HiddenColumns maps column letters ("A") to their hidden state.
	// SetColumnHidden maintains it.
	HiddenColumns map[string]bool

	// ColumnOutline maps column letters ("A") to outline levels (1-7).
	// SetColumnOutlineLevel maintains it.
	ColumnOutline map[string]int

	// FrozenRow and FrozenCol are the number of rows frozen at the top and
	// columns frozen at the left of the sheet (see FreezePanes). Both zero
	// means no freeze.
	FrozenRow int
	FrozenCol int

	// AutoFilterRange is the range carrying the sheet's autofilter buttons
	// ("A1:C10"); empty means none. See SetAutoFilter.
	AutoFilterRange string

	// Hyperlinks holds the links attached to cells of this worksheet.
	// Use AddHyperlink / AddInternalHyperlink / RemoveHyperlink to maintain it.
	Hyperlinks []*Hyperlink

	// Comments holds the cell notes (legacy comments) anchored on this
	// sheet. Use AddComment / GetComment / RemoveComment to maintain it.
	Comments []*Comment

	// PageSetup, PageMargins, PrintOptions, and Protection mirror the
	// sheet's print and protection settings. They are populated on load
	// for reading; changes persist only through the Set* methods, which
	// regenerate the elements on save (until then the loaded raw XML is
	// re-emitted verbatim).
	PageSetup    *PageSetup
	PageMargins  *PageMargins
	PrintOptions *PrintOptions
	Protection   *SheetProtection

	// pageLayoutDirty marks the page-layout models as edited through the
	// setters, so the saver regenerates those elements from the model.
	pageLayoutDirty bool

	// commentsDirty marks the comments model as edited through the API,
	// so the saver regenerates the comments and vmlDrawing parts instead
	// of preserving the loaded ones verbatim.
	commentsDirty bool

	// commentsPartPath is the package path of the sheet's comments part
	// as loaded (or last generated), and commentAuthors the authors list
	// keeping loaded author ids stable across regeneration.
	commentsPartPath string
	commentAuthors   []string

	// sourceXML caches the raw XML bytes of this worksheet as read from the
	// .xlsx file. When the sheet has not been modified this payload is
	// written back verbatim to preserve round-trip fidelity.
	sourceXML []byte

	// cachedParts holds the raw bytes of every part that accompanied this
	// sheet in the package it was last loaded from or saved to: the sheet's
	// .rels file plus all parts reachable through it (drawings, media,
	// charts, tables, pivot tables and caches, comments, printer settings,
	// …). Unmodified sheets re-emit these verbatim so relationships and
	// rIds in the cached sheet XML stay valid.
	cachedParts map[string][]byte

	// partPath is the package path this sheet's XML part was loaded from
	// (e.g. "xl/worksheets/sheet3.xml"). Feature parts (tables, drawings,
	// charts, pivot tables) are discovered through this path's .rels file
	// rather than a position-derived name, because Excel does not rename
	// sheet parts after deletions or reordering.
	partPath string

	// sheetID is the workbook.xml sheetId attribute as loaded (decimal
	// string). Preserving it keeps sheet identity stable across edits;
	// sheets created via AddWorksheet have an empty sheetID and are
	// assigned an unused id at save time.
	sheetID string

	// Raw XML of unmodeled sheet-level elements cached on load. When the
	// sheet is modified and its XML regenerated, these are re-emitted
	// verbatim (with relationship ids patched to the regenerated .rels) so
	// editing one cell does not delete the sheet's protection, print
	// setup, or legacy comment drawings.
	sheetProtectionXML string
	printOptionsXML    string
	pageMarginsXML     string
	pageSetupXML       string
	legacyDrawingXML   string
	legacyDrawingHFXML string

	// unmodeledRels lists the sheet relationships pointing at parts the
	// saver does not regenerate (comments, vmlDrawing, printerSettings,
	// …), with their original rIds and resolved package paths.
	unmodeledRels []unmodeledRel
}

// unmodeledRel is a preserved sheet relationship toward a part the library
// does not model. The parts themselves are kept in Worksheet.cachedParts
// and re-emitted verbatim alongside the regenerated sheet.
type unmodeledRel struct {
	id     string // original rId in the loaded sheet rels
	typ    string // relationship Type URI
	target string // resolved package path, e.g. "xl/comments/comments1.xml"
}

// Cells returns the Cells collection for this worksheet, enabling cell-level
// read and write operations via A1-style references.
func (ws *Worksheet) Cells() *Cells {
	return ws.cells
}

// parentWorkbook returns the Workbook owning this worksheet, or nil when the
// sheet's cell collection is not wired to a workbook.
func (ws *Worksheet) parentWorkbook() *Workbook {
	if ws == nil || ws.cells == nil {
		return nil
	}
	return ws.cells.wb
}

// AddWorksheet appends a new worksheet with the given name to the workbook
// and returns it. The returned sheet is fully wired for cell access and
// marked modified, so Save writes it as a new sheet part.
//
// The name must satisfy Excel's worksheet naming rules: 1–31 characters,
// none of the characters []:*?/\, no leading or trailing apostrophe, not
// the reserved name "History", and unique within the workbook
// (case-insensitive). An error is returned for invalid or duplicate names.
func (wb *Workbook) AddWorksheet(name string) (*Worksheet, error) {
	if wb == nil {
		return nil, fmt.Errorf("cells_foss: workbook is nil")
	}
	if err := wb.validateSheetName(name); err != nil {
		return nil, err
	}
	ws := &Worksheet{
		Name:     name,
		Index:    len(wb.Worksheets),
		Modified: true,
		cells:    &Cells{},
	}
	ws.cells.setParent(wb)
	ws.cells.setWorksheet(ws)
	wb.Worksheets = append(wb.Worksheets, ws)
	wb.Modified = true
	return ws, nil
}

// RenameWorksheet changes the name of the worksheet at the given index.
// The new name must satisfy the same Excel naming rules as AddWorksheet
// and must not collide with the other sheets of the workbook. Renaming
// marks the workbook modified so workbook.xml is regenerated on save.
//
// Note: formulas, defined names, and chart series that reference the old
// sheet name are not rewritten — Excel updates those references during a
// rename, while this library preserves their text verbatim.
func (wb *Workbook) RenameWorksheet(index int, newName string) error {
	if wb == nil {
		return fmt.Errorf("cells_foss: workbook is nil")
	}
	if index < 0 || index >= len(wb.Worksheets) {
		return fmt.Errorf("cells_foss: worksheet index %d out of range", index)
	}
	ws := wb.Worksheets[index]
	if err := wb.validateSheetNameExcept(newName, ws); err != nil {
		return err
	}
	ws.Name = newName
	wb.Modified = true
	return nil
}

// validateSheetName checks Excel's worksheet naming rules against the name
// and the sheets currently in the workbook.
func (wb *Workbook) validateSheetName(name string) error {
	return wb.validateSheetNameExcept(name, nil)
}

// validateSheetNameExcept is validateSheetName with the duplicate check
// skipping the sheet being renamed (except may be nil).
func (wb *Workbook) validateSheetNameExcept(name string, except *Worksheet) error {
	if name == "" {
		return fmt.Errorf("cells_foss: worksheet name is empty")
	}
	if utf8.RuneCountInString(name) > 31 {
		return fmt.Errorf("cells_foss: worksheet name %q is longer than 31 characters", name)
	}
	if strings.ContainsAny(name, `[]:*?/\`) {
		return fmt.Errorf(`cells_foss: worksheet name %q contains an invalid character (one of [ ] : * ? / \)`, name)
	}
	if strings.HasPrefix(name, "'") || strings.HasSuffix(name, "'") {
		return fmt.Errorf("cells_foss: worksheet name %q must not start or end with an apostrophe", name)
	}
	if strings.EqualFold(name, "History") {
		return fmt.Errorf("cells_foss: worksheet name %q is reserved by Excel", name)
	}
	for _, ws := range wb.Worksheets {
		if ws == except {
			continue
		}
		if strings.EqualFold(ws.Name, name) {
			return fmt.Errorf("cells_foss: a worksheet named %q already exists", name)
		}
	}
	return nil
}
