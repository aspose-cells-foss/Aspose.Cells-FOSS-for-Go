package cells_foss_test

import (
	"archive/zip"
	"errors"
	"math"
	"os"
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// writeTestPackage builds an .xlsx (OPC zip) from raw parts. It exists for
// tests that need package layouts the library itself never writes:
// non-canonical sheet part names, vmlDrawing relationships, shared formulas.
func writeTestPackage(t *testing.T, path string, parts map[string][]byte) {
	t.Helper()
	f, err := os.Create(path)
	if err != nil {
		t.Fatalf("create %s: %v", path, err)
	}
	defer f.Close()
	zw := zip.NewWriter(f)
	for name, data := range parts {
		w, err := zw.Create(name)
		if err != nil {
			t.Fatalf("zip create %s: %v", name, err)
		}
		if _, err := w.Write(data); err != nil {
			t.Fatalf("zip write %s: %v", name, err)
		}
	}
	if err := zw.Close(); err != nil {
		t.Fatalf("zip close: %v", err)
	}
}

func listZipEntries(t *testing.T, path string) []string {
	t.Helper()
	zr, err := zip.OpenReader(path)
	if err != nil {
		t.Fatalf("open zip %s: %v", path, err)
	}
	defer zr.Close()
	names := make([]string, 0, len(zr.File))
	for _, f := range zr.File {
		names = append(names, f.Name)
	}
	return names
}

const testRelsNS = "http://schemas.openxmlformats.org/package/2006/relationships"

const testRootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`

// TestVMLDrawingRelsDoNotBreakLoad covers the audit P0: a sheet whose rels
// contain a vmlDrawing part (legacy comments/text boxes — present in most
// real Excel files that have notes) must load, and the DrawingML part must
// be selected by relationship Type, not by target-path substring. A second
// sheet carries a shape-only drawing without a .rels part, which is legal
// OPC and must also load.
func TestVMLDrawingRelsDoNotBreakLoad(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "vml.xlsx")

	sheet1 := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<legacyDrawing r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
<drawing r:id="rId2" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
</worksheet>`
	// The vmlDrawing rel comes FIRST — the old target-substring match picked
	// it and then failed parsing VML as DrawingML.
	sheet1Rels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`
	vml := `<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shapetype id="_x0000_t202"/></xml>`
	drawing1 := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:oneCellAnchor>
<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
<xdr:ext cx="914400" cy="457200"/>
<xdr:pic>
<xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr>
<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
</xdr:pic>
<xdr:clientData/>
</xdr:oneCellAnchor>
</xdr:wsDr>`
	drawing1Rels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>`
	sheet2 := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData/>
<drawing r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
</worksheet>`
	sheet2Rels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing2.xml"/>
</Relationships>`
	// Shape-only drawing: no drawing2.xml.rels part at all.
	drawing2 := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
<Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":                 []byte(contentTypes),
		"_rels/.rels":                         []byte(testRootRels),
		"xl/workbook.xml":                     []byte(workbook),
		"xl/_rels/workbook.xml.rels":          []byte(workbookRels),
		"xl/worksheets/sheet1.xml":            []byte(sheet1),
		"xl/worksheets/_rels/sheet1.xml.rels": []byte(sheet1Rels),
		"xl/worksheets/sheet2.xml":            []byte(sheet2),
		"xl/worksheets/_rels/sheet2.xml.rels": []byte(sheet2Rels),
		"xl/drawings/vmlDrawing1.vml":         []byte(vml),
		"xl/drawings/drawing1.xml":            []byte(drawing1),
		"xl/drawings/_rels/drawing1.xml.rels": []byte(drawing1Rels),
		"xl/drawings/drawing2.xml":            []byte(drawing2),
		"xl/media/image1.png":                 cells_foss.MinimalPNG(),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook with vmlDrawing rel: %v", err)
	}
	pics := wb.Worksheets[0].Pictures
	if len(pics) != 1 {
		t.Fatalf("sheet 1 pictures = %d, want 1", len(pics))
	}
	if pics[0].Name != "Picture 1" {
		t.Errorf("picture name = %q", pics[0].Name)
	}
	if pics[0].Row != 2 || pics[0].Col != 1 {
		t.Errorf("picture anchor = (%d,%d), want (2,1)", pics[0].Row, pics[0].Col)
	}
	if pics[0].Width != 96 || pics[0].Height != 48 {
		t.Errorf("picture size = %dx%d, want 96x48", pics[0].Width, pics[0].Height)
	}
	if len(wb.Worksheets[1].Pictures) != 0 {
		t.Errorf("shape-only drawing should yield 0 pictures, got %d", len(wb.Worksheets[1].Pictures))
	}
}

// TestFeaturePartsFollowResolvedSheetPaths covers the audit P0: Excel does
// not rename sheet parts after deletions/reordering, so a workbook whose
// sheets live at sheet2.xml/sheet3.xml must still attach tables to the
// right sheet, and a modify+save must not duplicate the table part.
func TestFeaturePartsFollowResolvedSheetPaths(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "renamed_parts.xlsx")

	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Alpha" sheetId="5" r:id="rId1"/><sheet name="Beta" sheetId="6" r:id="rId2"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
</Relationships>`
	sheetAlpha := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>H1</t></is></c><c r="B1" t="inlineStr"><is><t>H2</t></is></c></row>
<row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c></row></sheetData>
<tableParts count="1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><tablePart r:id="rId1"/></tableParts>
</worksheet>`
	sheetAlphaRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>`
	table1 := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="7" name="TblA" displayName="TblA" ref="A1:B2" headerRowCount="1">
<tableColumns count="2"><tableColumn id="1" name="H1"/><tableColumn id="2" name="H2"/></tableColumns>
</table>`
	sheetBeta := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":                 []byte(contentTypes),
		"_rels/.rels":                         []byte(testRootRels),
		"xl/workbook.xml":                     []byte(workbook),
		"xl/_rels/workbook.xml.rels":          []byte(workbookRels),
		"xl/worksheets/sheet2.xml":            []byte(sheetAlpha),
		"xl/worksheets/_rels/sheet2.xml.rels": []byte(sheetAlphaRels),
		"xl/worksheets/sheet3.xml":            []byte(sheetBeta),
		"xl/tables/table1.xml":                []byte(table1),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	alpha, beta := wb.Worksheets[0], wb.Worksheets[1]
	if alpha.Name != "Alpha" || beta.Name != "Beta" {
		t.Fatalf("sheet names = %q, %q", alpha.Name, beta.Name)
	}
	if len(alpha.Tables) != 1 {
		t.Fatalf("Alpha tables = %d, want 1 (table must follow the resolved part path)", len(alpha.Tables))
	}
	if alpha.Tables[0].Name != "TblA" || alpha.Tables[0].Range != "A1:B2" {
		t.Errorf("Alpha table = %q %q", alpha.Tables[0].Name, alpha.Tables[0].Range)
	}
	if len(beta.Tables) != 0 {
		t.Errorf("Beta tables = %d, want 0", len(beta.Tables))
	}

	// Modify Alpha and save: the regenerated package must contain exactly
	// one table part (the old bug produced a second table with the same
	// workbook-unique name, which Excel rejects).
	alpha.Cells().Set("D9", "changed")
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}
	tableParts := 0
	for _, name := range listZipEntries(t, out) {
		if strings.HasPrefix(name, "xl/tables/") {
			tableParts++
		}
	}
	if tableParts != 1 {
		t.Errorf("saved package has %d table parts, want 1", tableParts)
	}

	reloaded, err := cells_foss.LoadWorkbook(out)
	if err != nil {
		t.Fatalf("reload saved: %v", err)
	}
	if len(reloaded.Worksheets[0].Tables) != 1 {
		t.Fatalf("reloaded Alpha tables = %d, want 1", len(reloaded.Worksheets[0].Tables))
	}
	if len(reloaded.Worksheets[1].Tables) != 0 {
		t.Errorf("reloaded Beta tables = %d, want 0", len(reloaded.Worksheets[1].Tables))
	}
}

// TestThemeColorsSurviveRegeneration covers the audit P0: Excel-authored
// files reference colors by theme (with tint) or legacy index. Loading such
// a file, modifying any cell, and saving regenerates styles.xml — the theme
// references must be re-emitted as theme=/indexed= attributes, not written
// into the rgb attribute (schema-invalid, Excel repair prompt).
func TestThemeColorsSurviveRegeneration(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "theme.xlsx")

	styles := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2">
<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
<font><b/><sz val="11"/><color theme="4" tint="0.499984740745262"/><name val="Calibri"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
</cellXfs>
</styleSheet>`
	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1"><c r="A1" s="1"><v>1</v></c></row>
<row r="2"><c r="B2"><v>2</v></c></row>
</sheetData>
<conditionalFormatting sqref="B1:B3">
<cfRule type="colorScale" priority="1">
<colorScale>
<cfvo type="min"/>
<cfvo type="max"/>
<color theme="5"/>
<color rgb="FFF8696B"/>
</colorScale>
</cfRule>
</conditionalFormatting>
</worksheet>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":        []byte(contentTypes),
		"_rels/.rels":                []byte(testRootRels),
		"xl/workbook.xml":            []byte(workbook),
		"xl/_rels/workbook.xml.rels": []byte(workbookRels),
		"xl/styles.xml":              []byte(styles),
		"xl/worksheets/sheet1.xml":   []byte(sheet),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	ws := wb.Worksheets[0]

	c, err := ws.Cells().Get("A1")
	if err != nil {
		t.Fatalf("Get A1: %v", err)
	}
	st := c.GetStyle()
	if st == nil || !st.Font.Bold {
		t.Fatalf("A1 style not loaded: %+v", st)
	}

	ws.Cells().Set("D1", "changed")
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}

	stylesRaw := string(readZipEntry(t, out, "xl/styles.xml"))
	if !strings.Contains(stylesRaw, `theme="1"`) {
		t.Error(`default font color theme="1" lost`)
	}
	if !strings.Contains(stylesRaw, `theme="4" tint="0.499984740745262"`) {
		t.Errorf("font theme+tint lost:\n%s", stylesRaw)
	}
	if !strings.Contains(stylesRaw, `indexed="64"`) {
		t.Error("fill fgColor indexed lost")
	}
	if strings.Contains(stylesRaw, `rgb="theme:`) || strings.Contains(stylesRaw, `rgb="indexed:`) {
		t.Errorf("theme/indexed color written into rgb attribute:\n%s", stylesRaw)
	}

	sheetRaw := string(readZipEntry(t, out, "xl/worksheets/sheet1.xml"))
	if !strings.Contains(sheetRaw, `<color theme="5">`) {
		t.Errorf("colorScale theme color lost:\n%s", sheetRaw)
	}
	if !strings.Contains(sheetRaw, `rgb="FFF8696B"`) {
		t.Error("colorScale rgb color lost")
	}
}

// TestDxfStylesRoundTripAndNoGrowth covers two audit P2 defects: repeated
// saves used to append a duplicate <dxf> entry for the same rule style
// (the block grew on every save), and loaded rules exposed no Style
// because nothing parsed the <dxf> contents back.
func TestDxfStylesRoundTripAndNoGrowth(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 5)
	cf := &cells_foss.ConditionalFormatting{
		Ref: "A1:A10",
		Rules: []*cells_foss.ConditionalFormattingRule{{
			Type:     cells_foss.CondTypeCellIs,
			Operator: cells_foss.CondOpGreaterThan,
			Formula:  "3",
			Style:    &cells_foss.Style{Font: &cells_foss.Font{Bold: true, Color: "FFFF0000"}},
		}},
	}
	if err := ws.AddConditionalFormatting(cf); err != nil {
		t.Fatalf("AddConditionalFormatting: %v", err)
	}

	dir := t.TempDir()
	p1 := filepath.Join(dir, "dxf1.xlsx")
	if err := wb.Save(p1); err != nil {
		t.Fatalf("Save 1: %v", err)
	}
	if n := strings.Count(string(readZipEntry(t, p1, "xl/styles.xml")), "<dxf>"); n != 1 {
		t.Errorf("first save: %d dxf entries, want 1", n)
	}

	// Second save (another edit): the cached entry is reused, not duplicated.
	ws.Cells().Set("B1", "x")
	p2 := filepath.Join(dir, "dxf2.xlsx")
	if err := wb.Save(p2); err != nil {
		t.Fatalf("Save 2: %v", err)
	}
	styles2 := string(readZipEntry(t, p2, "xl/styles.xml"))
	if n := strings.Count(styles2, "<dxf>"); n != 1 {
		t.Errorf("second save: %d dxf entries, want 1 (block must not grow)", n)
	}
	sheet2 := string(readZipEntry(t, p2, "xl/worksheets/sheet1.xml"))
	if !strings.Contains(sheet2, `dxfId="0"`) {
		t.Errorf("rule lost dxfId:\n%s", sheet2)
	}

	// Loaded rules expose the reconstructed style.
	loaded, err := cells_foss.LoadWorkbook(p2)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	lcf := loaded.Worksheets[0].ConditionalFormattings
	if len(lcf) != 1 || len(lcf[0].Rules) != 1 {
		t.Fatalf("loaded CFs = %+v", lcf)
	}
	rule := lcf[0].Rules[0]
	if rule.Style == nil || rule.Style.Font == nil {
		t.Fatalf("loaded rule.Style not reconstructed: %+v", rule.Style)
	}
	if !rule.Style.Font.Bold || rule.Style.Font.Color != "FFFF0000" {
		t.Errorf("reconstructed font = %+v", rule.Style.Font)
	}

	// A modified re-save of the loaded workbook keeps the single entry.
	loaded.Worksheets[0].Cells().Set("C1", "y")
	p3 := filepath.Join(dir, "dxf3.xlsx")
	if err := loaded.Save(p3); err != nil {
		t.Fatalf("Save 3: %v", err)
	}
	if n := strings.Count(string(readZipEntry(t, p3, "xl/styles.xml")), "<dxf>"); n != 1 {
		t.Errorf("third save: %d dxf entries, want 1", n)
	}
	if !strings.Contains(string(readZipEntry(t, p3, "xl/worksheets/sheet1.xml")), `dxfId="0"`) {
		t.Error("reloaded rule lost dxfId=0")
	}
}

// TestUnmodeledSheetPartsSurviveModification covers the audit P1: editing
// one cell of a sheet used to delete its comments, vmlDrawing, printer
// settings, page setup, and protection elements, because the regenerated
// sheet only re-emitted modeled companions.
func TestUnmodeledSheetPartsSurviveModification(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "comments.xlsx")

	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<sheetProtection sheet="1" password="1234"/>
<printOptions horizontalCentered="1"/>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<pageSetup paperSize="9" orientation="landscape" r:id="rId3"/>
<legacyDrawing r:id="rId2"/>
</worksheet>`
	sheetRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comments1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../printerSettings/printerSettings1.bin"/>
</Relationships>`
	comments := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<authors><author>Tester</author></authors>
<commentList count="1"><comment ref="A1" authorId="0"><text><r><t>note</t></r></text></comment></commentList>
</comments>`
	vml := `<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="_x0000_s1025" type="#_x0000_t202"><x:ClientData xmlns:x="excel" ObjectType="Note"/></v:shape></xml>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/comments/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":                     []byte(contentTypes),
		"_rels/.rels":                             []byte(testRootRels),
		"xl/workbook.xml":                         []byte(workbook),
		"xl/_rels/workbook.xml.rels":              []byte(workbookRels),
		"xl/worksheets/sheet1.xml":                []byte(sheet),
		"xl/worksheets/_rels/sheet1.xml.rels":     []byte(sheetRels),
		"xl/comments/comments1.xml":               []byte(comments),
		"xl/drawings/vmlDrawing1.vml":             []byte(vml),
		"xl/printerSettings/printerSettings1.bin": []byte{1, 2, 3, 4},
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	wb.Worksheets[0].Cells().Set("B2", "edit")
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}

	entries := listZipEntries(t, out)
	want := map[string]bool{
		"xl/comments/comments1.xml":               false,
		"xl/drawings/vmlDrawing1.vml":             false,
		"xl/printerSettings/printerSettings1.bin": false,
	}
	for _, name := range entries {
		if _, ok := want[name]; ok {
			want[name] = true
		}
	}
	for name, found := range want {
		if !found {
			t.Errorf("preserved part %s missing after modify+save", name)
		}
	}

	sheetRaw := string(readZipEntry(t, out, "xl/worksheets/sheet1.xml"))
	for _, frag := range []string{`<sheetProtection`, `orientation="landscape"`, `<printOptions`, `<pageMargins`, `<legacyDrawing`} {
		if !strings.Contains(sheetRaw, frag) {
			t.Errorf("sheet XML lost %s:\n%s", frag, sheetRaw)
		}
	}

	// The legacyDrawing/pageSetup r:ids must resolve in the new rels part.
	relsRaw := string(readZipEntry(t, out, "xl/worksheets/_rels/sheet1.xml.rels"))
	for _, typ := range []string{"/comments", "/vmlDrawing", "/printerSettings"} {
		if !strings.Contains(relsRaw, typ) {
			t.Errorf("sheet rels lost %s relationship:\n%s", typ, relsRaw)
		}
	}
	legacyRID := rawRIDAfter(sheetRaw, "<legacyDrawing")
	pageSetupRID := rawRIDAfter(sheetRaw, "<pageSetup")
	if legacyRID == "" || !strings.Contains(relsRaw, `Id="`+legacyRID+`"`) {
		t.Errorf("legacyDrawing r:id %q not declared in rels:\n%s", legacyRID, relsRaw)
	}
	if pageSetupRID == "" || !strings.Contains(relsRaw, `Id="`+pageSetupRID+`"`) {
		t.Errorf("pageSetup r:id %q not declared in rels:\n%s", pageSetupRID, relsRaw)
	}
	if !strings.Contains(relsRaw, "vmlDrawing1.vml") {
		t.Errorf("vml target lost:\n%s", relsRaw)
	}

	ctRaw := string(readZipEntry(t, out, "[Content_Types].xml"))
	if !strings.Contains(ctRaw, `Extension="vml"`) || !strings.Contains(ctRaw, "comments+xml") || !strings.Contains(ctRaw, `Extension="bin"`) {
		t.Errorf("content types lost preserved declarations:\n%s", ctRaw)
	}

	// The package still loads cleanly.
	if _, err := cells_foss.LoadWorkbook(out); err != nil {
		t.Fatalf("reload saved package: %v", err)
	}
}

// rawRIDAfter extracts the r:id value from the first tag starting at the
// given marker substring.
func rawRIDAfter(xmlStr, marker string) string {
	i := strings.Index(xmlStr, marker)
	if i < 0 {
		return ""
	}
	seg := xmlStr[i:]
	if end := strings.IndexByte(seg, '>'); end >= 0 {
		seg = seg[:end]
	}
	j := strings.Index(seg, `r:id="`)
	if j < 0 {
		return ""
	}
	rest := seg[j+len(`r:id="`):]
	if k := strings.IndexByte(rest, '"'); k >= 0 {
		return rest[:k]
	}
	return ""
}

// TestUnmodeledStyleDetailsSurviveRegeneration covers the audit P1: styles
// are modeled lossily (no underline, strikethrough, indent, rotation,
// border styles/colors, gradient fills), and regenerating styles.xml from
// the model used to strip all of it workbook-wide. Cached entries must be
// re-emitted verbatim; styles registered after the load are appended.
func TestUnmodeledStyleDetailsSurviveRegeneration(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "styles.xlsx")

	styles := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="170" formatCode="[h]:mm:ss"/></numFmts>
<fonts count="2">
<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><u/><strike/><b/><sz val="12"/><color rgb="FFFF0000"/><name val="Arial"/><vertAlign val="superscript"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><gradientFill><stop position="0"><color rgb="FF0000FF"/></stop><stop position="1"><color rgb="FFFFFFFF"/></stop></gradientFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="medium"><color rgb="FFFF0000"/></left><right/><top/><bottom/><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellStyleXfs>
<cellXfs count="2">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="170" fontId="1" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"><alignment indent="2" textRotation="45" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`
	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1"><c r="A1" s="1"><v>0.145833333333333</v></c><c r="B1"><v>2</v></c></row>
</sheetData>
</worksheet>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":        []byte(contentTypes),
		"_rels/.rels":                []byte(testRootRels),
		"xl/workbook.xml":            []byte(workbook),
		"xl/_rels/workbook.xml.rels": []byte(workbookRels),
		"xl/styles.xml":              []byte(styles),
		"xl/worksheets/sheet1.xml":   []byte(sheet),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	ws := wb.Worksheets[0]

	// Modify a cell and register a fresh style: forces styles.xml rebuild.
	ws.Cells().Set("B1", 99)
	bold := cells_foss.NewStyle()
	bold.Font.Bold = true
	bold.Font.Size = 14
	c, _ := ws.Cells().Get("B1")
	if err := c.SetStyle(bold); err != nil {
		t.Fatalf("SetStyle: %v", err)
	}

	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}

	stylesRaw := string(readZipEntry(t, out, "xl/styles.xml"))
	for _, want := range []string{
		`<u/>`, `<strike/>`, `vertAlign val="superscript"`, // font details
		`<gradientFill>`, `FF0000FF`, // gradient fill
		`style="medium"`,                  // border style
		`indent="2"`, `textRotation="45"`, // alignment details
		`numFmtId="170"`, `formatCode="[h]:mm:ss"`, // custom numFmt keeps its id
		`<cellStyles `, `<cellStyleXfs`, // workbook-level style blocks
	} {
		if !strings.Contains(stylesRaw, want) {
			t.Errorf("styles.xml lost %q:\n%s", want, stylesRaw)
		}
	}
	// The fresh style was appended: 3 xfs, and the cached xf[1] is intact.
	if !strings.Contains(stylesRaw, `<cellXfs count="3">`) {
		t.Errorf("cellXfs count wrong:\n%s", stylesRaw)
	}
	if strings.Count(stylesRaw, `numFmtId="170"`) < 2 {
		t.Error("cached xf referencing numFmtId 170 lost")
	}

	// A1 kept s="1" and still resolves to the preserved formatting.
	reloaded, err := cells_foss.LoadWorkbook(out)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	a1, err := reloaded.Worksheets[0].Cells().Get("A1")
	if err != nil {
		t.Fatalf("reload A1: %v", err)
	}
	if a1.GetStyle() == nil || a1.GetStyle().NumberFormat != "[h]:mm:ss" {
		t.Errorf("A1 style after reload: %+v", a1.GetStyle())
	}
}

// TestTwoCellAnchorPictureSizing covers the audit P1: Excel writes
// twoCellAnchor pictures without an explicit extent (size comes from the
// to marker), which loaded as 0×0 and re-saved as an invisible degenerate
// anchor. Non-PNG/JPEG payloads must also keep their real format instead
// of being relabeled "png".
func TestTwoCellAnchorPictureSizing(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "anchor.xlsx")

	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<drawing r:id="rId1"/>
</worksheet>`
	sheetRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`
	drawing := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:twoCellAnchor>
<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:pic>
<xdr:nvPicPr><xdr:cNvPr id="2" name="GifPic"/><xdr:cNvPicPr/></xdr:nvPicPr>
<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
</xdr:pic>
<xdr:clientData/>
</xdr:twoCellAnchor>
</xdr:wsDr>`
	drawingRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.gif"/>
</Relationships>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="gif" ContentType="image/gif"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>`

	gifData := []byte("GIF89a\x01\x00\x01\x00\x00\x00\x00;")
	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":                 []byte(contentTypes),
		"_rels/.rels":                         []byte(testRootRels),
		"xl/workbook.xml":                     []byte(workbook),
		"xl/_rels/workbook.xml.rels":          []byte(workbookRels),
		"xl/worksheets/sheet1.xml":            []byte(sheet),
		"xl/worksheets/_rels/sheet1.xml.rels": []byte(sheetRels),
		"xl/drawings/drawing1.xml":            []byte(drawing),
		"xl/drawings/_rels/drawing1.xml.rels": []byte(drawingRels),
		"xl/media/image1.gif":                 gifData,
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	ws := wb.Worksheets[0]
	if len(ws.Pictures) != 1 {
		t.Fatalf("pictures = %d, want 1", len(ws.Pictures))
	}
	pic := ws.Pictures[0]
	if pic.Format != "gif" {
		t.Errorf("format = %q, want gif", pic.Format)
	}
	// 3 default columns × 64px, 4 default rows × 20px.
	if pic.Width != 192 || pic.Height != 80 {
		t.Errorf("size = %dx%d, want 192x80 from to-marker", pic.Width, pic.Height)
	}

	// Modify + save: the gif must keep a .gif part name and content type.
	ws.Cells().Set("B9", "changed")
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}
	var gifParts int
	for _, name := range listZipEntries(t, out) {
		if strings.HasPrefix(name, "xl/media/") {
			gifParts++
			if !strings.HasSuffix(name, ".gif") {
				t.Errorf("media part = %q, want .gif extension", name)
			}
		}
	}
	if gifParts != 1 {
		t.Errorf("media parts = %d, want 1", gifParts)
	}
	ctRaw := string(readZipEntry(t, out, "[Content_Types].xml"))
	if !strings.Contains(ctRaw, `Extension="gif" ContentType="image/gif"`) {
		t.Errorf("gif content type missing:\n%s", ctRaw)
	}
}

// TestWorkbookLevelElementsSurviveRegeneration covers the audit P1:
// definedNames (named ranges), bookViews (active sheet/window state) and
// calcPr must survive workbook.xml regeneration, and loaded sheetId values
// must stay stable instead of being renumbered positionally.
func TestWorkbookLevelElementsSurviveRegeneration(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "names.xlsx")

	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="20000" windowHeight="12000" activeTab="1"/></bookViews>
<sheets><sheet name="S1" sheetId="7" r:id="rId1"/><sheet name="S2" sheetId="9" r:id="rId2"/></sheets>
<definedNames><definedName name="MyRange">S1!$A$1:$B$2</definedName></definedNames>
<calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`
	sheet := func(v int) string {
		return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1"><v>` + string(rune('0'+v)) + `</v></c></row></sheetData>
</worksheet>`
	}
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":        []byte(contentTypes),
		"_rels/.rels":                []byte(testRootRels),
		"xl/workbook.xml":            []byte(workbook),
		"xl/_rels/workbook.xml.rels": []byte(workbookRels),
		"xl/worksheets/sheet1.xml":   []byte(sheet(1)),
		"xl/worksheets/sheet2.xml":   []byte(sheet(2)),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	// Edit one sheet so workbook.xml is regenerated.
	wb.Worksheets[1].Cells().Set("B2", "changed")
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}

	wbRaw := string(readZipEntry(t, out, "xl/workbook.xml"))
	for _, want := range []string{
		`<definedName name="MyRange">S1!$A$1:$B$2</definedName>`,
		`activeTab="1"`,
		`calcId="191029"`,
		`sheetId="7"`,
		`sheetId="9"`,
	} {
		if !strings.Contains(wbRaw, want) {
			t.Errorf("workbook.xml lost %s:\n%s", want, wbRaw)
		}
	}
	// CT_Workbook order: bookViews < sheets < definedNames < calcPr.
	iSheets := strings.Index(wbRaw, "<sheets>")
	iNames := strings.Index(wbRaw, "<definedNames>")
	iCalc := strings.Index(wbRaw, "<calcPr")
	iViews := strings.Index(wbRaw, "<bookViews>")
	if !(iViews < iSheets && iSheets < iNames && iNames < iCalc) {
		t.Errorf("workbook.xml element order wrong: views=%d sheets=%d names=%d calc=%d", iViews, iSheets, iNames, iCalc)
	}
}

// TestRichTextAndPaddingSurviveSSTRebuild covers the audit P1: rich-text
// runs (<r>/<rPr>) and xml:space padding attributes must survive a
// sharedStrings rebuild triggered by adding a new string, and freshly
// written padded strings must carry xml:space="preserve" so Excel does not
// trim them.
func TestRichTextAndPaddingSurviveSSTRebuild(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "rich.xlsx")

	sst := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
<si><r><rPr><b/><color rgb="FFFF0000"/><sz val="11"/><rFont val="Calibri"/></rPr><t>Bold</t></r><r><t>Plain</t></r></si>
<si><t xml:space="preserve">  pad  </t></si>
</sst>`
	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="A2" t="s"><v>1</v></c></row></sheetData>
</worksheet>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":        []byte(contentTypes),
		"_rels/.rels":                []byte(testRootRels),
		"xl/workbook.xml":            []byte(workbook),
		"xl/_rels/workbook.xml.rels": []byte(workbookRels),
		"xl/sharedStrings.xml":       []byte(sst),
		"xl/worksheets/sheet1.xml":   []byte(sheet),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	ws := wb.Worksheets[0]
	if c, err := ws.Cells().Get("A2"); err != nil {
		t.Fatalf("Get A2: %v", err)
	} else if c.AsString() != "  pad  " {
		t.Errorf("A2 = %q", c.AsString())
	}

	// Adding strings forces the SST to be rebuilt.
	ws.Cells().Set("B1", "fresh")
	ws.Cells().Set("B2", "  fresh pad  ")
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}

	sstRaw := string(readZipEntry(t, out, "xl/sharedStrings.xml"))
	if !strings.Contains(sstRaw, "<rPr>") || !strings.Contains(sstRaw, "<t>Bold</t>") {
		t.Errorf("rich-text run lost on SST rebuild:\n%s", sstRaw)
	}
	if strings.Count(sstRaw, `xml:space="preserve"`) != 2 {
		t.Errorf("want 2 xml:space entries (loaded + fresh), got:\n%s", sstRaw)
	}
	if !strings.Contains(sstRaw, "<t>fresh</t>") {
		t.Errorf("new string missing:\n%s", sstRaw)
	}

	reloaded, err := cells_foss.LoadWorkbook(out)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	if c, err := reloaded.Worksheets[0].Cells().Get("A1"); err != nil {
		t.Fatalf("reload A1: %v", err)
	} else if c.AsString() != "BoldPlain" {
		t.Errorf("reload A1 = %q", c.AsString())
	}
	if c, err := reloaded.Worksheets[0].Cells().Get("B2"); err != nil {
		t.Fatalf("reload B2: %v", err)
	} else if c.AsString() != "  fresh pad  " {
		t.Errorf("reload B2 = %q", c.AsString())
	}
}

// TestRenameWorksheet covers the audit P1: renaming via direct ws.Name
// assignment was silently lost because nothing marked the workbook dirty;
// RenameWorksheet validates against Excel's rules and persists.
func TestRenameWorksheet(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	if _, err := wb.AddWorksheet("Data"); err != nil {
		t.Fatalf("AddWorksheet: %v", err)
	}
	if err := wb.RenameWorksheet(1, "Data2"); err != nil {
		t.Fatalf("RenameWorksheet: %v", err)
	}
	if wb.Worksheets[1].Name != "Data2" {
		t.Errorf("name = %q", wb.Worksheets[1].Name)
	}
	if !wb.Modified {
		t.Error("rename must mark the workbook modified")
	}
	if err := wb.RenameWorksheet(1, "sheet1"); err == nil {
		t.Error("collision with another sheet's name (case-insensitive) must be rejected")
	}
	if err := wb.RenameWorksheet(1, "bad/name"); err == nil {
		t.Error("invalid characters must be rejected")
	}
	if err := wb.RenameWorksheet(1, "Data2"); err != nil {
		t.Errorf("renaming to the sheet's own current name must be allowed: %v", err)
	}
	if err := wb.RenameWorksheet(9, "X"); err == nil {
		t.Error("out-of-range index must be rejected")
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "rename.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	reloaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	if reloaded.Worksheets[1].Name != "Data2" {
		t.Errorf("reloaded name = %q", reloaded.Worksheets[1].Name)
	}
	// Fresh sheets get unique sheetIds even when some sheets carry loaded ids.
	wbRaw := string(readZipEntry(t, p, "xl/workbook.xml"))
	if strings.Count(wbRaw, `sheetId="2"`) != 1 {
		t.Errorf("sheetId assignment:\n%s", wbRaw)
	}
}

// TestSharedAndArrayFormulasSurviveRoundTrip covers the audit P0: Excel
// writes filled-down formulas as shared groups (text only on the master,
// si-only slaves) and array formulas with t="array" ref=…. A load→modify→
// save cycle must preserve the <f> attributes instead of degrading slaves
// to hard-coded values, and a formula whose cached result is a string must
// stay t="str" instead of being pushed into the shared-string table.
func TestSharedAndArrayFormulasSurviveRoundTrip(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "shared.xlsx")

	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1">
<c r="A1"><f t="shared" ref="A1:A3" si="0">SUM(B1:C1)</f><v>6</v></c>
<c r="A2"><f t="shared" si="0"/><v>8</v></c>
<c r="A3"><f t="shared" si="0"/><v>10</v></c>
<c r="D1" t="str"><f>IF(TRUE,"yes","no")</f><v>yes</v></c>
<c r="E1"><f t="array" ref="E1:F1">SUM(B1:C1*2)</f><v>12</v></c>
</row>
<row r="2"><c r="B1"><v>1</v></c><c r="C1"><v>2</v></c></row>
</sheetData>
</worksheet>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":        []byte(contentTypes),
		"_rels/.rels":                []byte(testRootRels),
		"xl/workbook.xml":            []byte(workbook),
		"xl/_rels/workbook.xml.rels": []byte(workbookRels),
		"xl/worksheets/sheet1.xml":   []byte(sheet),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	ws := wb.Worksheets[0]

	a1, err := ws.Cells().Get("A1")
	if err != nil {
		t.Fatalf("Get A1: %v", err)
	}
	if a1.GetFormula() != "SUM(B1:C1)" {
		t.Errorf("A1 formula = %q", a1.GetFormula())
	}
	a2, err := ws.Cells().Get("A2")
	if err != nil {
		t.Fatalf("Get A2: %v", err)
	}
	if v, ok := a2.AsFloat64(); !ok || v != 8 {
		t.Errorf("A2 cached value = %v", a2.Value)
	}
	d1, err := ws.Cells().Get("D1")
	if err != nil {
		t.Fatalf("Get D1: %v", err)
	}
	if d1.AsString() != "yes" {
		t.Errorf("D1 = %q, want yes", d1.AsString())
	}

	// Any edit regenerates the sheet; the formula attributes must survive.
	ws.Cells().Set("G1", "x")
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, out, "xl/worksheets/sheet1.xml"))

	if !strings.Contains(sheetRaw, `t="shared" si="0" ref="A1:A3"`) {
		t.Errorf("shared master lost its attributes:\n%s", sheetRaw)
	}
	if n := strings.Count(sheetRaw, `si="0"`); n != 3 {
		t.Errorf("found %d si=\"0\" occurrences, want 3 (master + 2 slaves)", n)
	}
	if !strings.Contains(sheetRaw, `t="array" ref="E1:F1"`) {
		t.Error("array formula lost t/ref attributes")
	}
	if !strings.Contains(sheetRaw, `<c r="D1" t="str">`) || !strings.Contains(sheetRaw, "<v>yes</v>") {
		t.Error(`string formula result must stay inline as t="str"`)
	}

	sstRaw := string(readZipEntry(t, out, "xl/sharedStrings.xml"))
	if strings.Contains(sstRaw, "yes") {
		t.Error("formula string result leaked into sharedStrings.xml")
	}
	if !strings.Contains(sstRaw, "x") {
		t.Error("new plain string missing from sharedStrings.xml")
	}

	// The saved file reloads with values intact.
	reloaded, err := cells_foss.LoadWorkbook(out)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	rws := reloaded.Worksheets[0]
	if c, err := rws.Cells().Get("A2"); err != nil {
		t.Fatalf("reload A2: %v", err)
	} else if v, ok := c.AsFloat64(); !ok || v != 8 {
		t.Errorf("reload A2 = %v", c.Value)
	}
	if c, err := rws.Cells().Get("D1"); err != nil {
		t.Fatalf("reload D1: %v", err)
	} else if c.AsString() != "yes" {
		t.Errorf("reload D1 = %q", c.AsString())
	}
	if c, err := rws.Cells().Get("G1"); err != nil {
		t.Fatalf("reload G1: %v", err)
	} else if c.AsString() != "x" {
		t.Errorf("reload G1 = %q", c.AsString())
	}
}

// TestCFBetweenFormulasAndPriorities covers three audit P1 defects:
// a "between" rule must write two <formula> children (the nonstandard
// <formula2> element is not part of CT_CfRule), priorities must be unique
// and >= 1, and a DXF built from a partial Style must not emit
// <sz val="0"/> or <name val=""/> (schema violations).
func TestCFBetweenFormulasAndPriorities(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 5)

	between := &cells_foss.ConditionalFormatting{
		Ref: "A1:A10",
		Rules: []*cells_foss.ConditionalFormattingRule{{
			Type:     cells_foss.CondTypeCellIs,
			Operator: cells_foss.CondOpBetween,
			Formula:  "1",
			Formula2: "10",
			Style:    &cells_foss.Style{Font: &cells_foss.Font{Bold: true}},
		}},
	}
	if err := ws.AddConditionalFormatting(between); err != nil {
		t.Fatalf("AddConditionalFormatting: %v", err)
	}
	expr := &cells_foss.ConditionalFormatting{
		Ref: "B1:B10",
		Rules: []*cells_foss.ConditionalFormattingRule{{
			Type:     cells_foss.CondTypeCellIs,
			Operator: cells_foss.CondOpGreaterThan,
			Formula:  "0",
			Style:    &cells_foss.Style{Font: &cells_foss.Font{Italic: true}},
		}},
	}
	if err := ws.AddConditionalFormatting(expr); err != nil {
		t.Fatalf("AddConditionalFormatting: %v", err)
	}
	if between.Rules[0].Priority != 1 || expr.Rules[0].Priority != 2 {
		t.Errorf("priorities = %d, %d; want unique 1, 2", between.Rules[0].Priority, expr.Rules[0].Priority)
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "cf.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, p, "xl/worksheets/sheet1.xml"))
	if strings.Contains(sheetRaw, "<formula2>") {
		t.Errorf("nonstandard <formula2> element written:\n%s", sheetRaw)
	}
	if n := strings.Count(sheetRaw, "<formula>"); n != 3 {
		t.Errorf("found %d <formula> elements, want 3 (between writes two)", n)
	}
	if strings.Contains(sheetRaw, `priority="0"`) {
		t.Error("priority=0 violates ST_CfPriority")
	}
	stylesRaw := string(readZipEntry(t, p, "xl/styles.xml"))
	if strings.Contains(stylesRaw, `<sz val="0">`) || strings.Contains(stylesRaw, `<name val="">`) {
		t.Errorf("DXF wrote zero-size font or empty name:\n%s", stylesRaw)
	}

	reloaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	cfs := reloaded.Worksheets[0].ConditionalFormattings
	if len(cfs) != 2 {
		t.Fatalf("reloaded CFs = %d, want 2", len(cfs))
	}
	r := cfs[0].Rules[0]
	if r.Formula != "1" || r.Formula2 != "10" {
		t.Errorf("reloaded between formulas = %q, %q", r.Formula, r.Formula2)
	}
	if r.Priority != 1 || cfs[1].Rules[0].Priority != 2 {
		t.Errorf("reloaded priorities = %d, %d", r.Priority, cfs[1].Rules[0].Priority)
	}
}

// TestDataValidationPromptFields covers the audit P1: showInputMessage /
// promptTitle / prompt were dropped when a sheet was regenerated, and an
// empty Type was written as the invalid type="" attribute.
func TestDataValidationPromptFields(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	dv := &cells_foss.DataValidation{
		Type:             cells_foss.DataValidationTypeList,
		Formula1:         `"A,B"`,
		AllowBlank:       true,
		ShowInputMessage: true,
		PromptTitle:      "Pick",
		Prompt:           "Choose A or B",
	}
	if err := ws.AddDataValidation("A1:A5", dv); err != nil {
		t.Fatalf("AddDataValidation: %v", err)
	}
	if err := ws.AddDataValidation("B1:B5", &cells_foss.DataValidation{}); err == nil {
		t.Error("empty Type must be rejected")
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "prompt.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, p, "xl/worksheets/sheet1.xml"))
	for _, want := range []string{`showInputMessage="1"`, `promptTitle="Pick"`, `prompt="Choose A or B"`} {
		if !strings.Contains(sheetRaw, want) {
			t.Errorf("sheet XML missing %s:\n%s", want, sheetRaw)
		}
	}

	reloaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	rdv := reloaded.Worksheets[0].DataValidations[0]
	if !rdv.ShowInputMessage || rdv.PromptTitle != "Pick" || rdv.Prompt != "Choose A or B" {
		t.Errorf("reloaded prompt = %+v", rdv)
	}
}

// TestCellsRefValidation covers the audit P1: malformed references were
// accepted and written verbatim, producing <row r="0"> and <c r="!!"> XML
// that Excel rejects; equivalent spellings ("a1", "$A$1") created duplicate
// cells at the same address.
func TestCellsRefValidation(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	for _, bad := range []string{"", "1A", "A0", "A", "1", "!!", "A1B2", "A 1", "XFE1", "A1048577"} {
		err := ws.Cells().Set(bad, "x")
		var inv *cells_foss.InvalidRefError
		if !errors.As(err, &inv) {
			t.Errorf("Set(%q) error = %v, want InvalidRefError", bad, err)
		}
		if _, err := ws.Cells().Get(bad); !errors.As(err, &inv) {
			t.Errorf("Get(%q) error = %v, want InvalidRefError", bad, err)
		}
	}

	// Equivalent spellings address one canonical cell.
	if err := ws.Cells().Set("$b$2", "first"); err != nil {
		t.Fatalf("Set($b$2): %v", err)
	}
	if err := ws.Cells().Set("B2", "second"); err != nil {
		t.Fatalf("Set(B2): %v", err)
	}
	if len(ws.Cells().All()) != 1 {
		t.Errorf("cells = %d, want 1 (duplicate spellings must merge)", len(ws.Cells().All()))
	}
	c, err := ws.Cells().Get("b2")
	if err != nil {
		t.Fatalf("Get(b2): %v", err)
	}
	if c.Ref != "B2" || c.AsString() != "second" {
		t.Errorf("cell = %q %q", c.Ref, c.AsString())
	}

	// Valid extremes are accepted.
	if err := ws.Cells().Set("XFD1048576", 1); err != nil {
		t.Errorf("Set(XFD1048576): %v", err)
	}
	if err := ws.Cells().Remove("XFD1048576"); err != nil {
		t.Errorf("Remove(XFD1048576): %v", err)
	}

	// The saved sheet contains no row 0 and canonical refs only.
	dir := t.TempDir()
	p := filepath.Join(dir, "refs.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, p, "xl/worksheets/sheet1.xml"))
	if strings.Contains(sheetRaw, `r="0"`) || strings.Contains(sheetRaw, `<c r="b2"`) || strings.Contains(sheetRaw, "$") {
		t.Errorf("sheet XML has non-canonical refs:\n%s", sheetRaw)
	}
}

// TestBooleanAttributeWordForms covers the audit P1: ST_Boolean attributes
// legally carry "true"/"false" as well as "1"/"0"; decoding them into int
// made the whole workbook fail to load for spec-valid files from other
// producers.
func TestBooleanAttributeWordForms(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "bools.xlsx")

	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cols><col min="1" max="1" width="20" customWidth="true"/></cols>
<sheetData><row r="1" ht="30" customHeight="true"><c r="A1"><v>1</v></c></row></sheetData>
<dataValidations count="1">
<dataValidation type="list" allowBlank="true" showErrorMessage="false" sqref="A2:A5"><formula1>"X,Y"</formula1></dataValidation>
</dataValidations>
</worksheet>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":        []byte(contentTypes),
		"_rels/.rels":                []byte(testRootRels),
		"xl/workbook.xml":            []byte(workbook),
		"xl/_rels/workbook.xml.rels": []byte(workbookRels),
		"xl/worksheets/sheet1.xml":   []byte(sheet),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf(`LoadWorkbook with "true"/"false" attributes: %v`, err)
	}
	ws := wb.Worksheets[0]
	if ws.RowHeights[1] != 30 {
		t.Errorf("RowHeights[1] = %v, want 30", ws.RowHeights[1])
	}
	if ws.ColumnWidths["A"] != 20 {
		t.Errorf(`ColumnWidths["A"] = %v, want 20`, ws.ColumnWidths["A"])
	}
	if len(ws.DataValidations) != 1 {
		t.Fatalf("DataValidations = %d", len(ws.DataValidations))
	}
	dv := ws.DataValidations[0]
	if !dv.AllowBlank || dv.ShowErrorMessage {
		t.Errorf("AllowBlank=%v ShowErrorMessage=%v, want true/false", dv.AllowBlank, dv.ShowErrorMessage)
	}
}

// TestImplicitRowAndCellRefs covers the audit P2: ECMA-376 permits rows and
// cells to omit the r attribute (position is implicit); such cells were
// dropped or collapsed onto the empty reference.
func TestImplicitRowAndCellRefs(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "implicit.xlsx")

	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1"><c r="A1"><v>1</v></c><c><v>2</v></c></row>
<row><c><v>3</v></c><c r="D2"><v>4</v></c></row>
</sheetData>
</worksheet>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`
	contentTypes := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`

	writeTestPackage(t, src, map[string][]byte{
		"[Content_Types].xml":        []byte(contentTypes),
		"_rels/.rels":                []byte(testRootRels),
		"xl/workbook.xml":            []byte(workbook),
		"xl/_rels/workbook.xml.rels": []byte(workbookRels),
		"xl/worksheets/sheet1.xml":   []byte(sheet),
	})

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	ws := wb.Worksheets[0]
	want := map[string]float64{"A1": 1, "B1": 2, "A2": 3, "D2": 4}
	for ref, v := range want {
		c, err := ws.Cells().Get(ref)
		if err != nil {
			t.Errorf("Get(%s): %v", ref, err)
			continue
		}
		if got, ok := c.AsFloat64(); !ok || got != v {
			t.Errorf("%s = %v, want %v", ref, c.Value, v)
		}
	}
	if len(ws.Cells().All()) != 4 {
		t.Errorf("cells = %d, want 4", len(ws.Cells().All()))
	}
}

// TestNonFiniteNumbersBecomeErrorCells covers the audit P0: NaN/±Inf were
// serialized as <v>+Inf</v>/<v>NaN</v>, which are not valid xsd:double
// lexical forms — Excel rejects the file.
func TestNonFiniteNumbersBecomeErrorCells(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", math.Inf(1))
	ws.Cells().Set("A2", math.NaN())
	ws.Cells().Set("A3", 42.0)

	dir := t.TempDir()
	p := filepath.Join(dir, "inf.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, p, "xl/worksheets/sheet1.xml"))
	if strings.Contains(sheetRaw, "Inf") || strings.Contains(sheetRaw, "NaN") {
		t.Errorf("non-finite lexical form written:\n%s", sheetRaw)
	}
	if strings.Count(sheetRaw, `t="e"`) != 2 || !strings.Contains(sheetRaw, "#NUM!") {
		t.Errorf("want two #NUM! error cells:\n%s", sheetRaw)
	}

	reloaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	c, err := reloaded.Worksheets[0].Cells().Get("A1")
	if err != nil {
		t.Fatalf("Get A1: %v", err)
	}
	if ev, ok := c.Value.(cells_foss.ErrorValue); !ok || ev != cells_foss.ErrNum {
		t.Errorf("A1 = %v, want #NUM!", c.Value)
	}
}
