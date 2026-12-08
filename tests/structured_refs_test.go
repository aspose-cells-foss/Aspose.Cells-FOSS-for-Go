package cells_foss_test

import (
	"errors"
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// newTableSheet builds a worksheet with a "Sales" table over A1:B4:
//
//	A1="Region" B1="Amount"   (header row)
//	A2="North"  B2=100
//	A3="South"  B3=200
//	A4="North"  B4=300
func newTableSheet(t *testing.T) (*cells_foss.Workbook, *cells_foss.Worksheet) {
	t.Helper()
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	c := ws.Cells()
	rows := [][2]interface{}{
		{"Region", "Amount"},
		{"North", 100.0},
		{"South", 200.0},
		{"North", 300.0},
	}
	for i, row := range rows {
		ref := func(col string) string { return col + string(rune('1'+i)) }
		if err := c.Set(ref("A"), row[0]); err != nil {
			t.Fatalf("Set: %v", err)
		}
		if err := c.Set(ref("B"), row[1]); err != nil {
			t.Fatalf("Set: %v", err)
		}
	}
	tbl := ws.AddTable("A1:B4")
	if tbl == nil {
		t.Fatal("AddTable returned nil")
	}
	tbl.Name = "Sales"
	return wb, ws
}

func TestStructuredRef_AllFourForms(t *testing.T) {
	_, ws := newTableSheet(t)

	// TableName[Column] — data body only.
	assertCalc(t, ws, `SUM(Sales[Amount])`, 600.0)
	assertCalc(t, ws, `COUNT(Sales[Amount])`, 3.0)

	// TableName[[#Headers],[Column]] — the single header cell.
	assertCalc(t, ws, `Sales[[#Headers],[Amount]]`, "Amount")
	assertCalc(t, ws, `CONCAT(Sales[[#Headers],[Amount]])`, "Amount")

	// TableName[[#Data],[Column]] — same as TableName[Column].
	assertCalc(t, ws, `SUM(Sales[[#Data],[Amount]])`, 600.0)

	// TableName[[#All],[Column]] — header + data cells; SUM skips the text.
	assertCalc(t, ws, `SUM(Sales[[#All],[Amount]])`, 600.0)
	assertCalc(t, ws, `COUNT(Sales[[#All],[Amount]])`, 3.0)

	// Section-only form spans every column: usable as a VLOOKUP table.
	assertCalc(t, ws, `VLOOKUP("South",Sales[#All],2,FALSE)`, 200.0)
}

func TestStructuredRef_InLargerFormulas(t *testing.T) {
	_, ws := newTableSheet(t)

	// Arithmetic and nesting around calls carrying structured references.
	assertCalc(t, ws, `SUM(Sales[Amount])*2`, 1200.0)
	assertCalc(t, ws, `AVERAGE(Sales[Amount])-100`, 100.0)
	assertCalc(t, ws, `IF(SUM(Sales[Amount])>500,"big","small")`, "big")
	assertCalc(t, ws, `MAX(Sales[Amount])/MIN(Sales[Amount])`, 3.0)
}

func TestStructuredRef_CriteriaAndCaseInsensitivity(t *testing.T) {
	_, ws := newTableSheet(t)

	// Table and column names match case-insensitively.
	assertCalc(t, ws, `SUM(sales[amount])`, 600.0)
	assertCalc(t, ws, `SUM(SALES[AMOUNT])`, 600.0)

	// Criteria functions accept structured references.
	assertCalc(t, ws, `COUNTIF(Sales[Amount],">150")`, 2.0)
	assertCalc(t, ws, `SUMIF(Sales[Region],"North",Sales[Amount])`, 400.0)
	assertCalc(t, ws, `COUNTIFS(Sales[Region],"North",Sales[Amount],">150")`, 1.0)
	assertCalc(t, ws, `AVERAGEIF(Sales[Region],"North",Sales[Amount])`, 200.0)

	// A bracketed reference with an inner comma stays one argument.
	assertCalc(t, ws, `SUM(Sales[[#Data],[Amount]])`, 600.0)
}

func TestStructuredRef_UnknownTableAndColumn(t *testing.T) {
	_, ws := newTableSheet(t)

	assertCalcErr(t, ws, `SUM(Sales[[#Totals],[Amount]])`) // no totals row

	_, err := cells_foss.CalculateFormula(`SUM(Nope[Amount])`, ws)
	var fe *cells_foss.FormulaError
	if !errors.As(err, &fe) || !strings.Contains(fe.Reason, "unknown table") {
		t.Errorf("unknown table: got %v, want *FormulaError mentioning the table", err)
	}
	_, err = cells_foss.CalculateFormula(`SUM(Sales[Nope])`, ws)
	if !errors.As(err, &fe) || !strings.Contains(fe.Reason, "unknown column") {
		t.Errorf("unknown column: got %v, want *FormulaError mentioning the column", err)
	}
}

func TestStructuredRef_HeaderlessAndPositionalColumns(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	c := ws.Cells()
	c.Set("A1", 1.0)
	c.Set("B1", 10.0)
	c.Set("A2", 2.0)
	c.Set("B2", 20.0)

	// Header-less table with explicit Columns.
	tbl := ws.AddTable("A1:B2")
	tbl.Name = "Plain"
	tbl.HasHeaderRow = false
	tbl.Columns = []string{"Key", "Val"}
	assertCalc(t, ws, `SUM(Plain[Val])`, 30.0)
	assertCalc(t, ws, `SUM(Plain[Key])`, 3.0)

	// Header-less table without Columns falls back to positional names.
	ws2, err := wb.AddWorksheet("Sheet2")
	if err != nil {
		t.Fatalf("AddWorksheet: %v", err)
	}
	ws2.Cells().Set("A1", 5.0)
	ws2.Cells().Set("B1", 7.0)
	tbl2 := ws2.AddTable("A1:B1")
	tbl2.Name = "Pos"
	tbl2.HasHeaderRow = false
	assertCalc(t, ws, `SUM(Pos[Column2])`, 7.0)
}

func TestStructuredRef_CrossSheetAndRecalc(t *testing.T) {
	wb, ws := newTableSheet(t)
	other, err := wb.AddWorksheet("Summary")
	if err != nil {
		t.Fatalf("AddWorksheet: %v", err)
	}

	// Table names are workbook-scoped: another sheet resolves them too.
	assertCalc(t, other, `SUM(Sales[Amount])`, 600.0)

	// Recalculation follows dependencies through structured references:
	// turn the data cells into formulas and total them on the other sheet.
	b2, _ := ws.Cells().Get("B2")
	b2.SetFormula("100*2")
	b3, _ := ws.Cells().Get("B3")
	b3.SetFormula("100*3")
	b4, _ := ws.Cells().Get("B4")
	b4.SetFormula("100*4")
	other.Cells().Set("A1", nil)
	total, _ := other.Cells().Get("A1")
	total.SetFormula("SUM(Sales[Amount])")

	if err := wb.CalculateAll(); err != nil {
		t.Fatalf("CalculateAll: %v", err)
	}
	got, _ := other.Cells().Get("A1")
	if got.Value != 900.0 {
		t.Errorf("recalculated SUM(Sales[Amount]) = %v, want 900", got.Value)
	}
}

func TestStructuredRef_RoundTrip(t *testing.T) {
	wb, ws := newTableSheet(t)
	ws.Cells().Set("D1", nil)
	c1, _ := ws.Cells().Get("D1")
	c1.SetFormula("SUM(Sales[Amount])")

	dir := t.TempDir()
	p := filepath.Join(dir, "structrefs.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	loaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	lws := loaded.Worksheets[0]
	cell, err := lws.Cells().Get("D1")
	if err != nil {
		t.Fatalf("Get(D1): %v", err)
	}
	if cell.GetFormula() != "SUM(Sales[Amount])" {
		t.Errorf("formula after reload = %q", cell.GetFormula())
	}
	// The reloaded workbook still resolves the reference.
	v, err := cells_foss.CalculateFormula(cell.GetFormula(), lws)
	if err != nil {
		t.Fatalf("CalculateFormula after reload: %v", err)
	}
	if v != 600.0 {
		t.Errorf("reloaded SUM(Sales[Amount]) = %v, want 600", v)
	}
}
