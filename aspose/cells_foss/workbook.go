package cells_foss

import (
	"crypto/subtle"
	"fmt"
	"io"
)

// Workbook is the top-level object representing an Excel workbook.
// It owns the collection of worksheets and caches the original source XML
// so that unmodified parts can be written back without regeneration.
type Workbook struct {
	// Worksheets holds every sheet in the workbook in display order.
	Worksheets []*Worksheet

	// DefinedNames holds the workbook's named ranges and named formulas
	// (the <definedNames> block). Entries loaded from a file re-save
	// verbatim until edited through SetRefersTo/SetComment; use
	// AddDefinedName/GetDefinedName/RemoveDefinedName to manage them.
	DefinedNames []*DefinedName

	// SourceXML caches the raw XML bytes of the first worksheet as read from
	// the .xlsx file. When the workbook has not been modified this payload is
	// written back verbatim to preserve round-trip fidelity.
	SourceXML []byte

	// StylesXML caches the raw bytes of xl/styles.xml from the loaded file.
	// When the workbook is unmodified this payload is reused verbatim.
	StylesXML []byte

	// sstRaw caches the raw bytes of xl/sharedStrings.xml as loaded. When
	// the workbook is unmodified these bytes are written back verbatim.
	sstRaw []byte

	// sstBase is the shared-string table in its original order. Rebuilds
	// keep these entries at their original indices so cached worksheet XML
	// (which references strings by index) remains valid after save.
	sstBase []string

	// sstSI holds the raw XML of each shared-string entry, aligned with
	// sstBase. Rebuilds re-emit these entries verbatim so rich-text runs
	// (<r>/<rPr>), phonetic hints, and xml:space attributes survive even
	// when new strings force the table to be regenerated.
	sstSI []string

	// sourceZip caches the raw bytes of the loaded package (decrypted when
	// the file was encrypted). When nothing has been modified since the
	// load — or since the last save — these bytes are written back verbatim
	// so every part, including parts this library does not model (themes,
	// docProps, comments, calcChain, …), survives byte-for-byte.
	sourceZip []byte

	// origCT caches the content-type declarations of the package the
	// workbook was last loaded from or saved to. Parts written back
	// verbatim reuse their original declarations.
	origCT *contentTypesCache

	// dxfRaw holds the inner XML of the original <dxfs> block from
	// styles.xml. Regenerated style sheets keep these entries at their
	// original indices so conditional-formatting rules loaded from the
	// file keep valid dxfIds.
	dxfRaw string

	// dxfBaseCount is the number of <dxf> entries in dxfRaw.
	dxfBaseCount int

	// dxfStyles holds the reconstructed modeled subset of each cached
	// <dxf> entry, index-aligned with dxfRaw. Loaded conditional-format
	// rules expose their entry through rule.Style for inspection.
	dxfStyles []*Style

	// Per-entry raw XML of the loaded styles.xml tables. Regeneration
	// re-emits these entries verbatim at their original indices and
	// appends model-built entries for styles registered after the load,
	// so formatting details this library does not model (underline,
	// strikethrough, gradient fills, border styles and colors,
	// cellStyles, …) survive edits instead of being flattened.
	fontsRaw        []string
	fillsRaw        []string
	bordersRaw      []string
	cellXfsRaw      []string
	cellStyleXfsRaw string
	cellStylesRaw   string

	// stylePartIDs holds the font/fill/border table indices referenced by
	// each cached cellXfs entry, so a fresh style model-equal to a loaded
	// one reuses the existing table entry instead of duplicating it.
	stylePartIDs []stylePartIDs

	// customNumFmts maps the file's own <numFmts> ids to their format
	// codes; the allocator is seeded with it so cached numFmtId
	// references stay valid across regeneration.
	customNumFmts map[int]string

	// stylesBaseCount is the number of leading wb.styles entries backed
	// by the cached raw cellXfs entries.
	stylesBaseCount int

	// Raw XML of unmodeled workbook.xml elements (bookViews, calcPr),
	// cached on load and re-emitted verbatim whenever workbook.xml is
	// regenerated so view and calc settings survive edits. definedNames is
	// modeled separately (see DefinedNames).
	bookViewsXML string
	calcPrXML    string

	// styles is the ordered registry of Style records. Index 0 is always the
	// default cell style.  registerStyle / getStyle manage deduplication.
	styles []*Style

	// password, when non-empty, causes Save to encrypt the workbook using
	// ECMA-376 Agile Encryption (SHA-512 + AES-256-CBC).
	password string

	// Modified is set to true whenever cell data or styles change. The saver
	// uses this flag to decide whether to regenerate XML or reuse cached XML.
	Modified bool

	// FilePath is the on-disk path from which the workbook was loaded, or the
	// path to which it was last saved.
	FilePath string

	// vbaProject holds the VBA project data for macro-enabled workbooks.
	vbaProject *VBAProject
}

// stylePartIDs records the stylesheet table indices one cellXfs entry
// references.
type stylePartIDs struct {
	font   int
	fill   int
	border int
}

// SetPassword configures an open password for the workbook.  Subsequent
// calls to Save will produce an encrypted .xlsx file that requires this
// password to open.  Pass an empty string to remove password protection.
//
// The encrypted output uses the standard OLE/CFB container format with
// ECMA-376 Agile Encryption, compatible with Microsoft Excel.
func (wb *Workbook) SetPassword(password string) error {
	if wb == nil {
		return fmt.Errorf("cells_foss: workbook is nil")
	}
	wb.password = password
	wb.Modified = true
	return nil
}

// VerifyPassword reports whether pw matches the password that was used to
// encrypt this workbook (as set by SetPassword, or read from an encrypted
// file).  When the workbook was not loaded from an encrypted file and
// SetPassword has not been called, VerifyPassword returns true for any input.
//
// Deprecated: Returns true for any input when no password is set, and uses
// non-constant-time comparison. Use CheckPassword instead.
func (wb *Workbook) VerifyPassword(pw string) bool {
	if wb.password == "" {
		return true // no password set
	}
	return wb.password == pw
}

// CheckPassword returns true if the workbook is password-protected and the
// provided password matches. It returns false if no password is set, or if
// the password does not match. Uses constant-time comparison to prevent
// timing attacks.
func (wb *Workbook) CheckPassword(pw string) bool {
	if wb.password == "" {
		return false // no password set — not protected
	}
	return subtle.ConstantTimeCompare([]byte(wb.password), []byte(pw)) == 1
}

// registerStyle adds style to the workbook's style registry (deduplicating
// identical styles) and returns its zero-based index.  This index is used as
// the cell's StyleID (the s attribute in the XML).
func (wb *Workbook) registerStyle(style *Style) int {
	for i, s := range wb.styles {
		if stylesEqual(s, style) {
			return i
		}
	}
	id := len(wb.styles)
	wb.styles = append(wb.styles, style)
	wb.Modified = true
	return id
}

// getStyle returns the Style at index id, or nil when id is out of range.
func (wb *Workbook) getStyle(id int) *Style {
	if id < 0 || id >= len(wb.styles) {
		return nil
	}
	return wb.styles[id]
}

// stylesEqual reports whether two Style values are semantically identical.
func stylesEqual(a, b *Style) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return a.NumberFormat == b.NumberFormat &&
		fontEqual(a.Font, b.Font) &&
		fillEqual(a.Fill, b.Fill) &&
		alignmentEqual(a.Alignment, b.Alignment) &&
		borderEqual(a.Border, b.Border)
}

func fontEqual(a, b *Font) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return a.Name == b.Name && a.Size == b.Size &&
		a.Bold == b.Bold && a.Italic == b.Italic &&
		a.Color == b.Color &&
		a.Underline == b.Underline && a.Strikeout == b.Strikeout &&
		a.VertAlign == b.VertAlign
}

func fillEqual(a, b *Fill) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return a.Type == b.Type && a.Color == b.Color && a.BgColor == b.BgColor
}

func alignmentEqual(a, b *Alignment) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return a.Horizontal == b.Horizontal &&
		a.Vertical == b.Vertical &&
		a.WrapText == b.WrapText &&
		a.Indent == b.Indent &&
		a.TextRotation == b.TextRotation &&
		a.ShrinkToFit == b.ShrinkToFit
}

func borderEqual(a, b *Border) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	if !(a.Top == b.Top && a.Bottom == b.Bottom &&
		a.Left == b.Left && a.Right == b.Right &&
		a.Color == b.Color) {
		return false
	}
	if (a.Sides == nil) != (b.Sides == nil) {
		return false
	}
	return a.Sides == nil || *a.Sides == *b.Sides
}

// Load opens the .xlsx file at path and returns the populated Workbook.
// It is a convenience wrapper around LoadWorkbook that reads all sheets,
// resolves shared strings, and caches the raw XML of the first worksheet.
func Load(path string) (*Workbook, error) {
	return LoadWorkbook(path)
}

// NewWorkbook creates an empty Workbook containing a single blank worksheet
// named "Sheet1". The workbook is marked as modified so that the first Save
// call generates fresh XML.
func NewWorkbook() *Workbook {
	wb := &Workbook{
		Modified: true,
		styles:   []*Style{DefaultStyle()},
	}
	ws := &Worksheet{
		Name:     "Sheet1",
		Index:    0,
		Modified: true,
		cells:    &Cells{},
	}
	ws.cells.setParent(wb)
	ws.cells.setWorksheet(ws)
	wb.Worksheets = []*Worksheet{ws}
	return wb
}

// Save writes the workbook to the given file path in .xlsx format.
// When the workbook was loaded from a file and has not been modified, the
// original sheet XML is reused verbatim. Otherwise, all XML parts are
// regenerated from the in-memory model.
func (wb *Workbook) Save(path string) error {
	if wb == nil {
		return fmt.Errorf("cells_foss: cannot save a nil Workbook")
	}
	return SaveWorkbook(wb, path)
}

// SaveTo writes the workbook in .xlsx format to w — an HTTP response, a zip
// entry, a network connection, or any other stream. It behaves exactly like
// Save (byte-identical round-trip of unmodified packages, password
// encryption when one is set, cache refresh afterwards) but leaves FilePath
// unchanged, since the bytes were not written to a file.
func (wb *Workbook) SaveTo(w io.Writer) error {
	if wb == nil {
		return fmt.Errorf("cells_foss: cannot save a nil Workbook")
	}
	if w == nil {
		return fmt.Errorf("cells_foss: cannot save to a nil writer")
	}
	return saveWorkbookTo(wb, "", w)
}
