package cells_foss

// Alignment constants for the Horizontal and Vertical fields.
const (
	AlignLeft   = "left"
	AlignCenter = "center"
	AlignRight  = "right"
	AlignTop    = "top"
	AlignMiddle = "center"
	AlignBottom = "bottom"
)

// Fill type constants.
const (
	FillTypeNone    = "none"
	FillTypeSolid   = "solid"
	FillTypeGray125 = "gray125"
)

// ---------------------------------------------------------------------------
// Font
// ---------------------------------------------------------------------------

// Font describes the typographic properties applied to cell text.
type Font struct {
	// Name is the font family name (e.g. "Calibri", "Arial").
	Name string

	// Size is the font height in points.
	Size float64

	// Bold controls whether the text is rendered in bold weight.
	Bold bool

	// Italic controls whether the text is rendered in italic style.
	Italic bool

	// Color is the font colour as an ARGB hex string (e.g. "FF000000" for black).
	// An empty string means the default colour. Colors loaded from files may
	// also carry the "theme:N[:tint]" and "indexed:N" encodings, which are
	// written back as the corresponding XML attributes.
	Color string

	// Underline is the underline style: "" (none), "single", "double",
	// "singleAccounting", or "doubleAccounting".
	Underline string

	// Strikeout renders the text with a line through it.
	Strikeout bool

	// VertAlign is "" (baseline), "superscript", or "subscript".
	VertAlign string
}

// ---------------------------------------------------------------------------
// Fill
// ---------------------------------------------------------------------------

// Fill describes the background appearance of a cell.
type Fill struct {
	// Type is the fill pattern: "none", "solid", "gray125", or any other
	// ST_PatternType value ("lightDown", "darkGrid", …). Gradient fills
	// loaded from files are preserved verbatim on save but cannot be
	// created through this model yet.
	Type string

	// Color is the foreground colour for pattern fills as an ARGB hex
	// string (or a "theme:N[:tint]" / "indexed:N" encoding when loaded).
	Color string

	// BgColor is the background colour of pattern fills (the second colour
	// of "gray125"-style patterns). Empty omits the attribute.
	BgColor string
}

// ---------------------------------------------------------------------------
// Alignment
// ---------------------------------------------------------------------------

// Alignment controls how cell content is positioned within the cell bounds.
type Alignment struct {
	// Horizontal alignment: AlignLeft, AlignCenter, AlignRight, or "".
	Horizontal string

	// Vertical alignment: AlignTop, AlignMiddle, AlignBottom, or "".
	Vertical string

	// WrapText enables automatic line-wrapping when the cell content is wider
	// than the column.
	WrapText bool

	// Indent is the number of indent levels applied to left/right-aligned
	// text (0 = none).
	Indent int

	// TextRotation is the text rotation in degrees: 0-90 rotates up,
	// 91-180 maps to Excel's negative angles, and 255 is vertical text.
	TextRotation int

	// ShrinkToFit scales the text down to fit the column width.
	ShrinkToFit bool
}

// ---------------------------------------------------------------------------
// Border
// ---------------------------------------------------------------------------

// Border defines which sides of a cell have a visible rule and the colour of
// those rules.
type Border struct {
	Top    bool
	Bottom bool
	Left   bool
	Right  bool
	Color  string // ARGB hex; empty means default (black).

	// Sides carries the per-side line style and colour. When set, it takes
	// precedence over the booleans and Color above on save; when nil, each
	// enabled side is written as a "thin" rule in Color. Borders loaded
	// from files always populate Sides, so medium/double/dashed lines and
	// per-side colours survive regeneration.
	Sides *BorderSides
}

// BorderSides holds the four independently styled edges of a cell border.
type BorderSides struct {
	Left   BorderSide
	Right  BorderSide
	Top    BorderSide
	Bottom BorderSide
}

// BorderSide is one edge of a cell border. An empty Style means the edge
// has no visible rule; common styles are "thin", "medium", "thick",
// "double", "hair", "dashed", "dotted", "dashDot", and "mediumDashed".
type BorderSide struct {
	Style string
	Color string // ARGB hex or theme/indexed encoding; empty means automatic.
}

// ---------------------------------------------------------------------------
// Style
// ---------------------------------------------------------------------------

// Style groups font, fill, alignment, and border settings into a named
// formatting record. Multiple cells may share the same Style; the library
// automatically deduplicates identical styles during save.
type Style struct {
	Font      *Font
	Fill      *Fill
	Alignment *Alignment
	Border    *Border
	// NumberFormat is the number format code applied to the cell, e.g.
	// "0.00", "#,##0.00", "0%" or "yyyy-mm-dd". Codes known to Excel as
	// built-ins are stored under their standard numFmtId; any other code
	// is written as a custom <numFmt> entry in styles.xml. Empty (or
	// "General") means the General format. Dates and times are stored as
	// Excel serial numbers — see TimeToSerial and SerialToTime.
	NumberFormat string
}

// NewStyle returns a Style initialised with sensible defaults:
//
//	Font:      Calibri 11, black, no bold / italic
//	Fill:      none
//	Alignment: (not set)
//	Border:    (not set)
func NewStyle() *Style {
	return &Style{
		Font: &Font{
			Name:  "Calibri",
			Size:  11,
			Color: "FF000000",
		},
		Fill:   &Fill{Type: FillTypeNone},
		Border: &Border{},
	}
}

// DefaultStyle returns the implicit style applied to every cell that has not
// been assigned an explicit Style.  It matches the Excel default of Calibri 11
// with no special formatting.
func DefaultStyle() *Style {
	return NewStyle()
}
