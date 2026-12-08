package cells_foss

import (
	"fmt"
	"strconv"
	"strings"
)

// PageSetup models the sheet's printed-page settings (the CT_PageSetup
// subset this library exposes). Use Worksheet.SetPageSetup to change it;
// loaded sheets expose their settings for reading either way.
type PageSetup struct {
	// Orientation is "portrait" (default) or "landscape".
	Orientation string

	// PaperSize is the paper code (1 = Letter, 9 = A4, …); 0 omits it.
	PaperSize int

	// Scale is the print scale in percent (10-400); 0 omits it. Ignored
	// by Excel when FitToWidth/FitToHeight are set.
	Scale int

	// FitToWidth / FitToHeight are the fit-to-page dimensions in pages;
	// 0 omits the attribute.
	FitToWidth  int
	FitToHeight int

	// HorizontalDPI / VerticalDPI override the print resolution; 0 omits.
	HorizontalDPI int
	VerticalDPI   int
}

// PageMargins models the sheet's page margins in inches (CT_PageMargins).
type PageMargins struct {
	Left   float64
	Right  float64
	Top    float64
	Bottom float64
	Header float64
	Footer float64
}

// PrintOptions models the CT_PrintOptions subset: what Excel marks on the
// Page Setup → Sheet tab.
type PrintOptions struct {
	HorizontalCentered bool
	VerticalCentered   bool
	GridLines          bool
	Headings           bool
}

// SheetProtection models the sheetProtection element. While Sheet is true,
// the *locked operations below are blocked. The field values mirror the
// OOXML attribute semantics: FormatCells and friends default to true
// (blocked) in Excel, SelectLockedCells/SelectUnlockedCells default to
// false (allowed). Password holds Excel's hashed password string, not
// plaintext; this library does not compute or verify the hash.
type SheetProtection struct {
	Sheet     bool
	Password  string
	Objects   bool
	Scenarios bool

	FormatCells      bool
	FormatColumns    bool
	FormatRows       bool
	InsertColumns    bool
	InsertRows       bool
	InsertHyperlinks bool
	DeleteColumns    bool
	DeleteRows       bool
	Sort             bool
	AutoFilter       bool
	PivotTables      bool

	SelectLockedCells   bool
	SelectUnlockedCells bool
}

// NewSheetProtection returns protection settings matching Excel's defaults
// when protecting a sheet: every editing operation locked, cell selection
// allowed. The password is Excel's stored hash form — this library does
// not compute or verify it; pass "" for no password. Adjust individual
// flags before handing the value to Worksheet.SetSheetProtection.
func NewSheetProtection(password string) *SheetProtection {
	return &SheetProtection{
		Sheet:            true,
		Password:         password,
		FormatCells:      true,
		FormatColumns:    true,
		FormatRows:       true,
		InsertColumns:    true,
		InsertRows:       true,
		InsertHyperlinks: true,
		DeleteColumns:    true,
		DeleteRows:       true,
		Sort:             true,
		AutoFilter:       true,
		PivotTables:      true,
	}
}

// SetPageSetup replaces the sheet's page setup and marks it for
// regeneration on save. Passing nil removes the pageSetup element.
func (ws *Worksheet) SetPageSetup(ps *PageSetup) {
	ws.PageSetup = ps
	ws.markPageLayoutDirty()
}

// SetPageMargins replaces the sheet's page margins. Passing nil removes
// the pageMargins element.
func (ws *Worksheet) SetPageMargins(pm *PageMargins) {
	ws.PageMargins = pm
	ws.markPageLayoutDirty()
}

// SetPrintOptions replaces the sheet's print options. Passing nil removes
// the printOptions element.
func (ws *Worksheet) SetPrintOptions(po *PrintOptions) {
	ws.PrintOptions = po
	ws.markPageLayoutDirty()
}

// SetSheetProtection replaces the sheet's protection settings. Passing nil
// (or a value with Sheet=false and everything else zero) removes the
// sheetProtection element.
func (ws *Worksheet) SetSheetProtection(sp *SheetProtection) {
	ws.Protection = sp
	ws.markPageLayoutDirty()
}

func (ws *Worksheet) markPageLayoutDirty() {
	ws.pageLayoutDirty = true
	ws.Modified = true
	if ws.cells != nil && ws.cells.wb != nil {
		ws.cells.wb.Modified = true
	}
}

// ---------------------------------------------------------------------------
// Loading
// ---------------------------------------------------------------------------

type xmlSheetProtection struct {
	Sheet               bool   `xml:"sheet,attr"`
	Password            string `xml:"password,attr"`
	Objects             *bool  `xml:"objects,attr"`
	Scenarios           *bool  `xml:"scenarios,attr"`
	FormatCells         *bool  `xml:"formatCells,attr"`
	FormatColumns       *bool  `xml:"formatColumns,attr"`
	FormatRows          *bool  `xml:"formatRows,attr"`
	InsertColumns       *bool  `xml:"insertColumns,attr"`
	InsertRows          *bool  `xml:"insertRows,attr"`
	InsertHyperlinks    *bool  `xml:"insertHyperlinks,attr"`
	DeleteColumns       *bool  `xml:"deleteColumns,attr"`
	DeleteRows          *bool  `xml:"deleteRows,attr"`
	Sort                *bool  `xml:"sort,attr"`
	AutoFilter          *bool  `xml:"autoFilter,attr"`
	PivotTables         *bool  `xml:"pivotTables,attr"`
	SelectLockedCells   *bool  `xml:"selectLockedCells,attr"`
	SelectUnlockedCells *bool  `xml:"selectUnlockedCells,attr"`
}

type xmlPrintOptions struct {
	HorizontalCentered bool `xml:"horizontalCentered,attr"`
	VerticalCentered   bool `xml:"verticalCentered,attr"`
	GridLines          bool `xml:"gridLines,attr"`
	Headings           bool `xml:"headings,attr"`
}

type xmlPageMargins struct {
	Left   float64 `xml:"left,attr"`
	Right  float64 `xml:"right,attr"`
	Top    float64 `xml:"top,attr"`
	Bottom float64 `xml:"bottom,attr"`
	Header float64 `xml:"header,attr"`
	Footer float64 `xml:"footer,attr"`
}

type xmlPageSetup struct {
	Orientation   string `xml:"orientation,attr"`
	PaperSize     int    `xml:"paperSize,attr"`
	Scale         int    `xml:"scale,attr"`
	FitToWidth    int    `xml:"fitToWidth,attr"`
	FitToHeight   int    `xml:"fitToHeight,attr"`
	HorizontalDPI int    `xml:"horizontalDpi,attr"`
	VerticalDPI   int    `xml:"verticalDpi,attr"`
}

// boolDefault resolves a schema-defaulted boolean attribute: the CT
// operation-lock attributes default to true, the rest to false.
func boolDefault(p *bool, def bool) bool {
	if p == nil {
		return def
	}
	return *p
}

// loadPageLayout parses the modeled page-layout elements of a sheet into
// the Worksheet fields. The raw elements stay cached for verbatim
// re-emission until a setter marks the layout dirty.
func loadPageLayout(ws *Worksheet, sheet *xmlWorksheet) {
	if p := sheet.SheetProtection; p != nil {
		ws.Protection = &SheetProtection{
			Sheet:               p.Sheet,
			Password:            p.Password,
			Objects:             boolDefault(p.Objects, false),
			Scenarios:           boolDefault(p.Scenarios, false),
			FormatCells:         boolDefault(p.FormatCells, true),
			FormatColumns:       boolDefault(p.FormatColumns, true),
			FormatRows:          boolDefault(p.FormatRows, true),
			InsertColumns:       boolDefault(p.InsertColumns, true),
			InsertRows:          boolDefault(p.InsertRows, true),
			InsertHyperlinks:    boolDefault(p.InsertHyperlinks, true),
			DeleteColumns:       boolDefault(p.DeleteColumns, true),
			DeleteRows:          boolDefault(p.DeleteRows, true),
			Sort:                boolDefault(p.Sort, true),
			AutoFilter:          boolDefault(p.AutoFilter, true),
			PivotTables:         boolDefault(p.PivotTables, true),
			SelectLockedCells:   boolDefault(p.SelectLockedCells, false),
			SelectUnlockedCells: boolDefault(p.SelectUnlockedCells, false),
		}
	}
	if p := sheet.PrintOptions; p != nil {
		ws.PrintOptions = &PrintOptions{
			HorizontalCentered: p.HorizontalCentered,
			VerticalCentered:   p.VerticalCentered,
			GridLines:          p.GridLines,
			Headings:           p.Headings,
		}
	}
	if m := sheet.PageMargins; m != nil {
		ws.PageMargins = &PageMargins{
			Left: m.Left, Right: m.Right, Top: m.Top,
			Bottom: m.Bottom, Header: m.Header, Footer: m.Footer,
		}
	}
	if s := sheet.PageSetup; s != nil {
		ws.PageSetup = &PageSetup{
			Orientation:   s.Orientation,
			PaperSize:     s.PaperSize,
			Scale:         s.Scale,
			FitToWidth:    s.FitToWidth,
			FitToHeight:   s.FitToHeight,
			HorizontalDPI: s.HorizontalDPI,
			VerticalDPI:   s.VerticalDPI,
		}
	}
}

// ---------------------------------------------------------------------------
// Saving
// ---------------------------------------------------------------------------

func buildSheetProtectionXML(sp *SheetProtection) string {
	if sp == nil || !sp.Sheet {
		return ""
	}
	var b strings.Builder
	b.WriteString("<sheetProtection")
	if sp.Password != "" {
		fmt.Fprintf(&b, ` password="%s"`, xmlEscapeAttr(sp.Password))
	}
	writeBoolAttr(&b, "sheet", sp.Sheet)
	writeBoolAttr(&b, "objects", sp.Objects)
	writeBoolAttr(&b, "scenarios", sp.Scenarios)
	writeBoolAttr(&b, "formatCells", sp.FormatCells)
	writeBoolAttr(&b, "formatColumns", sp.FormatColumns)
	writeBoolAttr(&b, "formatRows", sp.FormatRows)
	writeBoolAttr(&b, "insertColumns", sp.InsertColumns)
	writeBoolAttr(&b, "insertRows", sp.InsertRows)
	writeBoolAttr(&b, "insertHyperlinks", sp.InsertHyperlinks)
	writeBoolAttr(&b, "deleteColumns", sp.DeleteColumns)
	writeBoolAttr(&b, "deleteRows", sp.DeleteRows)
	writeBoolAttr(&b, "selectLockedCells", sp.SelectLockedCells)
	writeBoolAttr(&b, "sort", sp.Sort)
	writeBoolAttr(&b, "autoFilter", sp.AutoFilter)
	writeBoolAttr(&b, "pivotTables", sp.PivotTables)
	writeBoolAttr(&b, "selectUnlockedCells", sp.SelectUnlockedCells)
	b.WriteString("/>")
	return b.String()
}

// writeBoolAttr writes name="1"/name="0" explicitly; the schema defaults
// differ per attribute, so generated elements always carry full state.
func writeBoolAttr(b *strings.Builder, name string, v bool) {
	if v {
		fmt.Fprintf(b, ` %s="1"`, name)
	} else {
		fmt.Fprintf(b, ` %s="0"`, name)
	}
}

func buildPrintOptionsXML(po *PrintOptions) string {
	if po == nil {
		return ""
	}
	var b strings.Builder
	b.WriteString("<printOptions")
	if po.HorizontalCentered {
		b.WriteString(` horizontalCentered="1"`)
	}
	if po.VerticalCentered {
		b.WriteString(` verticalCentered="1"`)
	}
	if po.GridLines {
		b.WriteString(` gridLines="1"`)
	}
	if po.Headings {
		b.WriteString(` headings="1"`)
	}
	b.WriteString("/>")
	return b.String()
}

func marginStr(v float64) string {
	return strconv.FormatFloat(v, 'g', -1, 64)
}

func buildPageMarginsXML(pm *PageMargins) string {
	if pm == nil {
		return ""
	}
	return fmt.Sprintf(`<pageMargins left="%s" right="%s" top="%s" bottom="%s" header="%s" footer="%s"/>`,
		marginStr(pm.Left), marginStr(pm.Right), marginStr(pm.Top),
		marginStr(pm.Bottom), marginStr(pm.Header), marginStr(pm.Footer))
}

// buildPageSetupXML renders the pageSetup element, carrying over the
// printerSettings relationship id from the loaded element when present.
func buildPageSetupXML(ps *PageSetup, printerRID string) string {
	if ps == nil {
		return ""
	}
	var b strings.Builder
	b.WriteString("<pageSetup")
	if ps.PaperSize != 0 {
		fmt.Fprintf(&b, ` paperSize="%d"`, ps.PaperSize)
	}
	if ps.Scale != 0 {
		fmt.Fprintf(&b, ` scale="%d"`, ps.Scale)
	}
	if ps.FitToWidth != 0 {
		fmt.Fprintf(&b, ` fitToWidth="%d"`, ps.FitToWidth)
	}
	if ps.FitToHeight != 0 {
		fmt.Fprintf(&b, ` fitToHeight="%d"`, ps.FitToHeight)
	}
	if ps.HorizontalDPI != 0 {
		fmt.Fprintf(&b, ` horizontalDpi="%d"`, ps.HorizontalDPI)
	}
	if ps.VerticalDPI != 0 {
		fmt.Fprintf(&b, ` verticalDpi="%d"`, ps.VerticalDPI)
	}
	if ps.Orientation != "" {
		fmt.Fprintf(&b, ` orientation="%s"`, xmlEscapeAttr(ps.Orientation))
	}
	if printerRID != "" {
		fmt.Fprintf(&b, ` r:id="%s"`, xmlEscapeAttr(printerRID))
	}
	b.WriteString("/>")
	return b.String()
}
