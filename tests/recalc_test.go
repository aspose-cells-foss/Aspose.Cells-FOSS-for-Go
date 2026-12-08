package cells_foss_test

import (
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// setFormulaCell creates (or reuses) a cell and stores formula text on it.
func setFormulaCell(t *testing.T, ws *cells_foss.Worksheet, ref, formula string) {
	t.Helper()
	if err := ws.Cells().Set(ref, nil); err != nil {
		t.Fatalf("Set(%s): %v", ref, err)
	}
	cell, err := ws.Cells().Get(ref)
	if err != nil {
		t.Fatalf("Get(%s): %v", ref, err)
	}
	cell.SetFormula(formula)
}

func cellValue(t *testing.T, ws *cells_foss.Worksheet, ref string) interface{} {
	t.Helper()
	cell, err := ws.Cells().Get(ref)
	if err != nil {
		t.Fatalf("Get(%s): %v", ref, err)
	}
	return cell.Value
}

func TestRecalc_MultiHopCrossSheet(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	s1 := wb.Worksheets[0]
	s2, err := wb.AddWorksheet("Data Sheet")
	if err != nil {
		t.Fatalf("AddWorksheet: %v", err)
	}

	s1.Cells().Set("A1", 5.0)
	setFormulaCell(t, s1, "A2", "A1+1")
	setFormulaCell(t, s1, "A3", "A2*2")
	setFormulaCell(t, s2, "B1", "'Sheet1'!A3+1")
	setFormulaCell(t, s1, "C1", "SUM('Data Sheet'!B1:B1)*2")

	if err := wb.CalculateAll(); err != nil {
		t.Fatalf("CalculateAll: %v", err)
	}

	if v := cellValue(t, s1, "A2"); v != 6.0 {
		t.Errorf("Sheet1!A2 = %v, want 6", v)
	}
	if v := cellValue(t, s1, "A3"); v != 12.0 {
		t.Errorf("Sheet1!A3 = %v, want 12", v)
	}
	if v := cellValue(t, s2, "B1"); v != 13.0 {
		t.Errorf("'Data Sheet'!B1 = %v, want 13", v)
	}
	// The chain back to Sheet1 must see the freshly computed cross-sheet
	// value, proving the ordering resolved both directions.
	if v := cellValue(t, s1, "C1"); v != 26.0 {
		t.Errorf("Sheet1!C1 = %v, want 26", v)
	}
	// Formula text is preserved.
	if c, _ := s1.Cells().Get("A3"); c.GetFormula() != "A2*2" {
		t.Errorf("formula text changed: %q", c.GetFormula())
	}
}

func TestRecalc_DiamondDependencies(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	ws.Cells().Set("A1", 2.0)
	setFormulaCell(t, ws, "B1", "A1*2")
	setFormulaCell(t, ws, "C1", "A1+10")
	setFormulaCell(t, ws, "D1", "B1+C1")
	setFormulaCell(t, ws, "E1", "SUM(B1:D1)")

	if err := wb.CalculateAll(); err != nil {
		t.Fatalf("CalculateAll: %v", err)
	}
	if v := cellValue(t, ws, "B1"); v != 4.0 {
		t.Errorf("B1 = %v, want 4", v)
	}
	if v := cellValue(t, ws, "C1"); v != 12.0 {
		t.Errorf("C1 = %v, want 12", v)
	}
	if v := cellValue(t, ws, "D1"); v != 16.0 {
		t.Errorf("D1 = %v, want 16", v)
	}
	if v := cellValue(t, ws, "E1"); v != 32.0 {
		t.Errorf("E1 = %v, want 32", v)
	}
}

func TestRecalc_CycleYieldsErrValue(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	// Two-cell cycle plus a formula downstream of it.
	setFormulaCell(t, ws, "A1", "B1+1")
	setFormulaCell(t, ws, "B1", "A1+1")
	setFormulaCell(t, ws, "C1", "A1*2")
	// A healthy formula and a self-referencing cell stay independent.
	setFormulaCell(t, ws, "D1", "2*3")
	setFormulaCell(t, ws, "E1", "E1+1")

	err := wb.CalculateAll()
	if err != nil {
		t.Fatalf("CalculateAll must not fail on cycles: %v", err)
	}
	for _, ref := range []string{"A1", "B1", "C1", "E1"} {
		if v := cellValue(t, ws, ref); v != cells_foss.ErrValue {
			t.Errorf("%s = %#v, want #VALUE!", ref, v)
		}
	}
	if v := cellValue(t, ws, "D1"); v != 6.0 {
		t.Errorf("D1 = %v, want 6 (unaffected by the cycle)", v)
	}
}

func TestRecalc_EvaluationFailureStoresErrValue(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	setFormulaCell(t, ws, "A1", "NoSuchSheet!B2+1") // structural failure → #VALUE!
	setFormulaCell(t, ws, "A2", "1/0")              // error values stay values

	if err := wb.CalculateAll(); err != nil {
		t.Fatalf("CalculateAll: %v", err)
	}
	if v := cellValue(t, ws, "A1"); v != cells_foss.ErrValue {
		t.Errorf("A1 = %#v, want #VALUE!", v)
	}
	if v := cellValue(t, ws, "A2"); v != cells_foss.ErrDiv0 {
		t.Errorf("A2 = %#v, want #DIV/0!", v)
	}
}

func TestRecalc_SharedFormulaSlavesSkipped(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "shared.xlsx")

	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1">
<c r="A1"><f t="shared" ref="A1:A2" si="0">B1*2</f><v>123</v></c>
<c r="A2"><f t="shared" si="0"/><v>99</v></c>
<c r="B1"><v>2</v></c>
<c r="B2"><v>7</v></c>
</row>
</sheetData>
</worksheet>`
	workbook := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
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

	if err := wb.CalculateAll(); err != nil {
		t.Fatalf("CalculateAll: %v", err)
	}
	// The master carries formula text and is recalculated (stale cache 123 → 4).
	if v := cellValue(t, ws, "A1"); v != 4.0 {
		t.Errorf("master A1 = %v, want 4", v)
	}
	// The slave has no formula text of its own and keeps its cached value.
	if v := cellValue(t, ws, "A2"); v != 99.0 {
		t.Errorf("slave A2 = %v, want the preserved cache 99", v)
	}
	if c, _ := ws.Cells().Get("A2"); c.GetFormula() != "" {
		t.Errorf("slave gained formula text %q", c.GetFormula())
	}
}

func TestRecalc_ModifiedFlagsAndSavedCache(t *testing.T) {
	dir := t.TempDir()
	first := filepath.Join(dir, "calc1.xlsx")

	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 2.0)
	setFormulaCell(t, ws, "A2", "A1*3")
	setFormulaCell(t, ws, "A3", `IF(A2>5,"big","small")`)
	if err := wb.Save(first); err != nil {
		t.Fatalf("Save: %v", err)
	}

	// Load fresh: nothing is modified, formula caches are empty.
	loaded, err := cells_foss.LoadWorkbook(first)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	lws := loaded.Worksheets[0]
	if loaded.Modified || lws.Modified {
		t.Fatalf("freshly loaded workbook should not be modified (wb=%v ws=%v)",
			loaded.Modified, lws.Modified)
	}

	if err := loaded.CalculateAll(); err != nil {
		t.Fatalf("CalculateAll: %v", err)
	}
	if !lws.Modified {
		t.Error("CalculateAll changed cell values but the sheet is not Modified")
	}
	if !loaded.Modified {
		t.Error("CalculateAll changed cell values but the workbook is not Modified")
	}

	// Saving must now carry the cached results in the sheet XML.
	out := filepath.Join(dir, "calc2.xlsx")
	if err := loaded.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, out, "xl/worksheets/sheet1.xml"))
	if !strings.Contains(sheetRaw, "<f>A1*3</f>") || !strings.Contains(sheetRaw, "<v>6</v>") {
		t.Errorf("saved sheet lacks the cached numeric result:\n%s", sheetRaw)
	}
	if !strings.Contains(sheetRaw, `t="str"`) || !strings.Contains(sheetRaw, "<v>big</v>") {
		t.Errorf("saved sheet lacks the cached string result:\n%s", sheetRaw)
	}

	// Reloading the recalculated file and recalculating again is a no-op:
	// values are unchanged, so Modified flags stay clear and the preserved
	// source XML survives.
	reloaded, err := cells_foss.LoadWorkbook(out)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	if err := reloaded.CalculateAll(); err != nil {
		t.Fatalf("CalculateAll (second pass): %v", err)
	}
	if reloaded.Modified || reloaded.Worksheets[0].Modified {
		t.Errorf("recalculating correct caches must not mark modified (wb=%v ws=%v)",
			reloaded.Modified, reloaded.Worksheets[0].Modified)
	}
	if v := cellValue(t, reloaded.Worksheets[0], "A2"); v != 6.0 {
		t.Errorf("reloaded A2 = %v, want 6", v)
	}
	if c, _ := reloaded.Worksheets[0].Cells().Get("A3"); c.AsString() != "big" {
		t.Errorf("reloaded A3 = %q, want big", c.AsString())
	}
}

func TestRecalc_CalculateSheet(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	s1 := wb.Worksheets[0]
	s2, err := wb.AddWorksheet("Other")
	if err != nil {
		t.Fatalf("AddWorksheet: %v", err)
	}

	s2.Cells().Set("A1", 10.0) // constant precedent on the other sheet
	s1.Cells().Set("A1", 1.0)
	setFormulaCell(t, s1, "A2", "A1+Other!A1")
	setFormulaCell(t, s1, "A3", "A2*2")
	setFormulaCell(t, s2, "B1", "A1*5") // formula on the other sheet

	s1.Modified, s2.Modified, wb.Modified = false, false, false

	if err := s1.CalculateSheet(); err != nil {
		t.Fatalf("CalculateSheet: %v", err)
	}
	if v := cellValue(t, s1, "A2"); v != 11.0 {
		t.Errorf("Sheet1!A2 = %v, want 11", v)
	}
	if v := cellValue(t, s1, "A3"); v != 22.0 {
		t.Errorf("Sheet1!A3 = %v, want 22", v)
	}
	// Only the target sheet receives results and Modified flags.
	if v := cellValue(t, s2, "B1"); v != nil {
		t.Errorf("Other!B1 = %v, want no result written", v)
	}
	if !s1.Modified {
		t.Error("target sheet must be marked modified")
	}
	if s2.Modified {
		t.Error("other sheet must not be marked modified")
	}
	if !wb.Modified {
		t.Error("workbook must be marked modified")
	}

	// A worksheet that was never attached to a workbook recalculates
	// without panicking; it simply has no cells wired up.
	detached := &cells_foss.Worksheet{Name: "Detached"}
	if err := detached.CalculateSheet(); err != nil {
		t.Errorf("CalculateSheet on a detached worksheet: %v", err)
	}
}

func TestRecalc_NilReceivers(t *testing.T) {
	var wb *cells_foss.Workbook
	if err := wb.CalculateAll(); err == nil {
		t.Error("CalculateAll on a nil workbook must fail")
	}
	var ws *cells_foss.Worksheet
	if err := ws.CalculateSheet(); err == nil {
		t.Error("CalculateSheet on a nil worksheet must fail")
	}
}
