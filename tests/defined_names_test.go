package cells_foss_test

import (
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// definedNamesPackage builds a two-sheet workbook carrying a definedNames
// block with workbook-scoped, sheet-scoped, hidden, and commented entries.
func definedNamesPackage(t *testing.T, path string) {
	t.Helper()
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets>
<definedNames>
<definedName name="MyRange">S1!$A$1:$B$2</definedName>
<definedName name="SheetLocal" comment="per-sheet" localSheetId="1">S2!$C$1</definedName>
<definedName name="Secret" hidden="1">S1!$Z$9</definedName>
</definedNames>
</workbook>`
	workbookRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>`
	sheet := func() string {
		return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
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
	writeTestPackage(t, path, map[string][]byte{
		"[Content_Types].xml":        []byte(contentTypes),
		"_rels/.rels":                []byte(testRootRels),
		"xl/workbook.xml":            []byte(workbook),
		"xl/_rels/workbook.xml.rels": []byte(workbookRels),
		"xl/worksheets/sheet1.xml":   []byte(sheet()),
		"xl/worksheets/sheet2.xml":   []byte(sheet()),
	})
}

func TestDefinedNamesLoadModelAndRoundTrip(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "names.xlsx")
	definedNamesPackage(t, src)

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	if len(wb.DefinedNames) != 3 {
		t.Fatalf("DefinedNames = %d, want 3", len(wb.DefinedNames))
	}

	dn := wb.GetDefinedName("myrange") // case-insensitive, like Excel
	if dn == nil {
		t.Fatalf("GetDefinedName(myrange) = nil")
	}
	if dn.RefersTo != "S1!$A$1:$B$2" || dn.LocalSheet != 0 {
		t.Errorf("MyRange = %+v", dn)
	}
	local := wb.GetDefinedName("SheetLocal")
	if local == nil || local.LocalSheet != 2 || local.Comment != "per-sheet" {
		t.Errorf("SheetLocal = %+v, want LocalSheet 2 (1-based) and comment", local)
	}
	hidden := wb.GetDefinedName("Secret")
	if hidden == nil || !hidden.Hidden {
		t.Errorf("Secret = %+v, want hidden", hidden)
	}

	// Edit one cell so workbook.xml is regenerated; all three entries must
	// survive with their attributes.
	wb.Worksheets[0].Cells().Set("B9", "x")
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}
	wbRaw := string(readZipEntry(t, out, "xl/workbook.xml"))
	for _, want := range []string{
		`name="MyRange"`, `S1!$A$1:$B$2`,
		`name="SheetLocal"`, `localSheetId="1"`, `comment="per-sheet"`,
		`name="Secret"`, `hidden="1"`,
	} {
		if !strings.Contains(wbRaw, want) {
			t.Errorf("workbook.xml lost %q:\n%s", want, wbRaw)
		}
	}

	reloaded, err := cells_foss.LoadWorkbook(out)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	if len(reloaded.DefinedNames) != 3 {
		t.Errorf("reloaded DefinedNames = %d, want 3", len(reloaded.DefinedNames))
	}
}

func TestDefinedNamesAddEditRemove(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	if _, err := wb.AddWorksheet("Data"); err != nil {
		t.Fatalf("AddWorksheet: %v", err)
	}
	wb.Worksheets[0].Cells().Set("A1", 10)

	if err := wb.AddDefinedName(&cells_foss.DefinedName{
		Name:     "TaxRate",
		RefersTo: "0.19",
		Comment:  "VAT",
	}); err != nil {
		t.Fatalf("AddDefinedName: %v", err)
	}
	if err := wb.AddDefinedName(&cells_foss.DefinedName{
		Name:       "LocalRange",
		RefersTo:   "Data!$A$1:$A$10",
		LocalSheet: 2, // 1-based → sheet index 1 ("Data")
	}); err != nil {
		t.Fatalf("AddDefinedName scoped: %v", err)
	}
	if !wb.Modified {
		t.Error("AddDefinedName must mark the workbook modified")
	}

	// Validation rejects Excel-illegal names (LOG10 included: column LOG
	// is inside the sheet area, so it resembles a cell reference).
	for _, bad := range []string{"A1", "XFD1048576", "LOG10", "R1C1", "1st", "has space", "bad!name", "_xlnm.Print_Titles", "TaxRate"} {
		if err := wb.AddDefinedName(&cells_foss.DefinedName{Name: bad, RefersTo: "0"}); err == nil {
			t.Errorf("AddDefinedName(%q) should fail", bad)
		}
	}
	// A ref-looking name whose column exceeds XFD is not a cell reference
	// and is legal.
	if err := wb.AddDefinedName(&cells_foss.DefinedName{Name: "XFE1", RefersTo: "0"}); err != nil {
		t.Errorf("AddDefinedName(XFE1): %v", err)
	}
	// Sheet-scoped names must reference an existing sheet.
	if err := wb.AddDefinedName(&cells_foss.DefinedName{Name: "Far", RefersTo: "0", LocalSheet: 9}); err == nil {
		t.Error("LocalSheet beyond the workbook must be rejected")
	}

	// Edit through the API, then remove one entry.
	tax := wb.GetDefinedName("taxrate")
	if tax == nil {
		t.Fatalf("GetDefinedName(taxrate) = nil")
	}
	tax.SetRefersTo("0.21", wb)
	if err := wb.RemoveDefinedName("XFE1"); err != nil {
		t.Fatalf("RemoveDefinedName: %v", err)
	}
	if err := wb.RemoveDefinedName("missing"); err == nil {
		t.Error("RemoveDefinedName(missing) should fail")
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "names.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	wbRaw := string(readZipEntry(t, p, "xl/workbook.xml"))
	if !strings.Contains(wbRaw, "<definedNames>") {
		t.Fatalf("definedNames block missing:\n%s", wbRaw)
	}
	for _, want := range []string{
		`name="TaxRate"`, `0.21`, `comment="VAT"`,
		`name="LocalRange"`, `localSheetId="1"`,
	} {
		if !strings.Contains(wbRaw, want) {
			t.Errorf("workbook.xml missing %q:\n%s", want, wbRaw)
		}
	}
	if strings.Contains(wbRaw, "XFE1") {
		t.Error("removed name still present")
	}

	reloaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	tax2 := reloaded.GetDefinedName("TaxRate")
	if tax2 == nil || tax2.RefersTo != "0.21" || tax2.Comment != "VAT" {
		t.Errorf("reloaded TaxRate = %+v", tax2)
	}
	loc := reloaded.GetDefinedName("LocalRange")
	if loc == nil || loc.LocalSheet != 2 || loc.RefersTo != "Data!$A$1:$A$10" {
		t.Errorf("reloaded LocalRange = %+v", loc)
	}
}

func TestDefinedNamesRemovedFromEmptyWorkbook(t *testing.T) {
	// A workbook without names must not emit an empty <definedNames/> block.
	wb := cells_foss.NewWorkbook()
	wb.Worksheets[0].Cells().Set("A1", 1)
	dir := t.TempDir()
	p := filepath.Join(dir, "empty.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	wbRaw := string(readZipEntry(t, p, "xl/workbook.xml"))
	if strings.Contains(wbRaw, "definedNames") {
		t.Errorf("empty definedNames block written:\n%s", wbRaw)
	}
}
