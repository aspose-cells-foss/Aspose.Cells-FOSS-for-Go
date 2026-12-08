package cells_foss_test

import (
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

func TestHiddenRowsColumnsAndOutline(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", "h")
	ws.Cells().Set("A3", "v")

	if err := ws.SetRowHidden(2, true); err != nil { // hidden empty row
		t.Fatalf("SetRowHidden: %v", err)
	}
	if err := ws.SetRowOutlineLevel(3, 1); err != nil {
		t.Fatalf("SetRowOutlineLevel: %v", err)
	}
	if err := ws.SetColumnHidden("b", true); err != nil { // letter normalized
		t.Fatalf("SetColumnHidden: %v", err)
	}
	if err := ws.SetColumnOutlineLevel("C", 2); err != nil {
		t.Fatalf("SetColumnOutlineLevel: %v", err)
	}
	// Validation.
	if err := ws.SetRowHidden(0, true); err == nil {
		t.Error("row 0 must be rejected")
	}
	if err := ws.SetRowOutlineLevel(1, 8); err == nil {
		t.Error("outline level 8 must be rejected")
	}
	if err := ws.SetColumnHidden("1A", true); err == nil {
		t.Error("invalid column must be rejected")
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "hidden.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, p, "xl/worksheets/sheet1.xml"))
	for _, want := range []string{
		`<row r="2" hidden="1"`,
		`outlineLevel="1"`,
		`<col min="2" max="2" hidden="1"`,
		`<col min="3" max="3" outlineLevel="2"`,
	} {
		if !strings.Contains(sheetRaw, want) {
			t.Errorf("sheet XML missing %q:\n%s", want, sheetRaw)
		}
	}

	reloaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	rws := reloaded.Worksheets[0]
	if !rws.HiddenRows[2] {
		t.Error("HiddenRows[2] lost")
	}
	if rws.RowOutline[3] != 1 {
		t.Errorf("RowOutline[3] = %d", rws.RowOutline[3])
	}
	if !rws.HiddenColumns["B"] {
		t.Error("HiddenColumns[B] lost")
	}
	if rws.ColumnOutline["C"] != 2 {
		t.Errorf("ColumnOutline[C] = %d", rws.ColumnOutline["C"])
	}

	// Row ops shift hidden rows and outline levels.
	if err := rws.InsertRow(2); err != nil {
		t.Fatalf("InsertRow: %v", err)
	}
	if !rws.HiddenRows[3] || rws.HiddenRows[2] {
		t.Errorf("hidden row did not shift: %v", rws.HiddenRows)
	}
	if rws.RowOutline[4] != 1 {
		t.Errorf("outline did not shift: %v", rws.RowOutline)
	}
	if err := rws.DeleteRow(3); err != nil {
		t.Fatalf("DeleteRow: %v", err)
	}
	if rws.HiddenRows[3] {
		t.Error("deleted row's hidden state should be dropped")
	}

	// Unhiding clears the entry.
	if err := rws.SetRowHidden(2, false); err != nil {
		t.Fatalf("SetRowHidden(false): %v", err)
	}
	if _, ok := rws.HiddenRows[2]; ok {
		t.Error("unhidden row should leave no entry")
	}
}

func TestHiddenColumnsWithoutWidth(t *testing.T) {
	// A hidden column with no explicit width must load and re-save with
	// hidden="1" and no width attribute (Excel writes it that way).
	dir := t.TempDir()
	src := filepath.Join(dir, "hcol.xlsx")
	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cols><col min="2" max="3" hidden="1"/></cols>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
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
	if !ws.HiddenColumns["B"] || !ws.HiddenColumns["C"] {
		t.Fatalf("HiddenColumns = %v", ws.HiddenColumns)
	}
	if len(ws.ColumnWidths) != 0 {
		t.Errorf("no widths expected, got %v", ws.ColumnWidths)
	}

	ws.Cells().Set("D1", "x") // force regeneration
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, out, "xl/worksheets/sheet1.xml"))
	if !strings.Contains(sheetRaw, `hidden="1"`) {
		t.Errorf("hidden lost:\n%s", sheetRaw)
	}
	if strings.Contains(sheetRaw, `width="0"`) {
		t.Errorf("width=0 written for width-less hidden column:\n%s", sheetRaw)
	}
}
