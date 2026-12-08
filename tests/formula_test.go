package cells_foss_test

import (
	"path/filepath"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

func TestFormula_SetGetAndRoundTrip(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	c := wb.Worksheets[0].Cells()

	c.Set("A1", float64(10))
	c.Set("A2", float64(20))
	c.Set("A3", float64(30))

	c.Set("A4", nil)
	ca4, _ := c.Get("A4")
	ca4.SetFormula("SUM(A1:A3)")

	if ca4.GetFormula() != "SUM(A1:A3)" {
		t.Errorf("GetFormula = %q", ca4.GetFormula())
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "formula.xlsx")
	wb.Save(p)

	loaded, _ := cells_foss.LoadWorkbook(p)
	cell, _ := loaded.Worksheets[0].Cells().Get("A4")
	if cell.GetFormula() != "SUM(A1:A3)" {
		t.Errorf("formula after reload = %q", cell.GetFormula())
	}
}

func TestCalculateFormula_AllFunctions(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	c := ws.Cells()

	// Row range.
	c.Set("A1", float64(10))
	c.Set("A2", float64(20))
	c.Set("A3", float64(30))

	tests := []struct {
		formula string
		want    float64
	}{
		{"SUM(A1:A3)", 60},
		{"AVERAGE(A1:A3)", 20},
		{"MAX(A1:A3)", 30},
		{"MIN(A1:A3)", 10},
		{"COUNT(A1:A3)", 3},
	}
	for _, tc := range tests {
		r, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: %v", tc.formula, err)
		} else if r != tc.want {
			t.Errorf("%s = %v, want %v", tc.formula, r, tc.want)
		}
	}

	// Multi-column range (A1=10, A2=20, B1=1, B2=2).
	c.Set("B1", float64(1))
	c.Set("B2", float64(2))
	r, _ := cells_foss.CalculateFormula("SUM(A1:B2)", ws)
	if r != float64(33) {
		t.Errorf("SUM(A1:B2) = %v, want 33", r)
	}

	// Skips non-numeric.
	c.Set("A1", "text")
	r, _ = cells_foss.CalculateFormula("SUM(A1:A3)", ws)
	if r != float64(50) {
		t.Errorf("SUM with text = %v, want 50", r)
	}

	// Boolean values.
	c.Set("A1", true)
	c.Set("A2", false)
	r, _ = cells_foss.CalculateFormula("SUM(A1:A2)", ws)
	if r != float64(1) {
		t.Errorf("SUM bool = %v, want 1", r)
	}

	// Errors.
	if _, err := cells_foss.CalculateFormula("UNKNOWN(A1:A5)", ws); err == nil {
		t.Error("unsupported function should error")
	}
	if _, err := cells_foss.CalculateFormula("", ws); err == nil {
		t.Error("empty formula should error")
	}
}

func TestCalculateFormula_CONCAT(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	c := ws.Cells()

	c.Set("A1", "Hello")
	c.Set("A2", " ")
	c.Set("A3", "World")

	r, err := cells_foss.CalculateFormula("CONCAT(A1:A3)", ws)
	if err != nil {
		t.Fatalf("CONCAT: %v", err)
	}
	if r != "Hello World" {
		t.Errorf("CONCAT = %v, want 'Hello World'", r)
	}

	// CONCAT with multiple arguments
	r, err = cells_foss.CalculateFormula("CONCAT(A1, A2, A3)", ws)
	if err != nil {
		t.Fatalf("CONCAT multi: %v", err)
	}
	if r != "Hello World" {
		t.Errorf("CONCAT multi = %v, want 'Hello World'", r)
	}
}

func TestCalculateFormula_IF(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	c := ws.Cells()

	c.Set("A1", float64(10))
	c.Set("A2", float64(20))

	// IF with comparison
	r, err := cells_foss.CalculateFormula("IF(A1>5, \"yes\", \"no\")", ws)
	if err != nil {
		t.Fatalf("IF: %v", err)
	}
	if r != "yes" {
		t.Errorf("IF = %v, want 'yes'", r)
	}

	// IF with false condition
	r, err = cells_foss.CalculateFormula("IF(A1>15, \"yes\", \"no\")", ws)
	if err != nil {
		t.Fatalf("IF false: %v", err)
	}
	if r != "no" {
		t.Errorf("IF false = %v, want 'no'", r)
	}

	// IF without false value
	r, err = cells_foss.CalculateFormula("IF(A1>15, \"yes\")", ws)
	if err != nil {
		t.Fatalf("IF no false: %v", err)
	}
	if r != false {
		t.Errorf("IF no false = %v, want false", r)
	}
}

func TestCalculateFormula_COUNTIF(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	c := ws.Cells()

	c.Set("A1", float64(10))
	c.Set("A2", float64(20))
	c.Set("A3", float64(30))
	c.Set("A4", float64(10))

	// COUNTIF with exact match
	r, err := cells_foss.CalculateFormula("COUNTIF(A1:A4, 10)", ws)
	if err != nil {
		t.Fatalf("COUNTIF: %v", err)
	}
	if r != float64(2) {
		t.Errorf("COUNTIF = %v, want 2", r)
	}

	// COUNTIF with comparison
	r, err = cells_foss.CalculateFormula("COUNTIF(A1:A4, \">15\")", ws)
	if err != nil {
		t.Fatalf("COUNTIF >: %v", err)
	}
	if r != float64(2) {
		t.Errorf("COUNTIF > = %v, want 2", r)
	}
}

func TestCalculateFormula_VLOOKUP(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	c := ws.Cells()

	// Create a lookup table
	c.Set("A1", "Apple")
	c.Set("B1", float64(1.5))
	c.Set("A2", "Banana")
	c.Set("B2", float64(0.5))
	c.Set("A3", "Cherry")
	c.Set("B3", float64(2.0))

	// VLOOKUP to find Banana's price
	r, err := cells_foss.CalculateFormula("VLOOKUP(\"Banana\", A1:B3, 2)", ws)
	if err != nil {
		t.Fatalf("VLOOKUP: %v", err)
	}
	if r != float64(0.5) {
		t.Errorf("VLOOKUP = %v, want 0.5", r)
	}

	// VLOOKUP for Cherry
	r, err = cells_foss.CalculateFormula("VLOOKUP(\"Cherry\", A1:B3, 2)", ws)
	if err != nil {
		t.Fatalf("VLOOKUP Cherry: %v", err)
	}
	if r != float64(2.0) {
		t.Errorf("VLOOKUP Cherry = %v, want 2.0", r)
	}

	// VLOOKUP defaults to range_lookup=TRUE (approximate match on data
	// sorted ascending), so a value past the last row matches that row,
	// exactly like Excel.
	r, err = cells_foss.CalculateFormula("VLOOKUP(\"Durian\", A1:B3, 2)", ws)
	if err != nil {
		t.Fatalf("VLOOKUP approximate past-last: %v", err)
	}
	if r != float64(2.0) {
		t.Errorf("VLOOKUP approximate past-last = %v, want 2.0 (Cherry row)", r)
	}

	// An exact-match lookup that misses yields the #N/A value, not an error.
	r, err = cells_foss.CalculateFormula("VLOOKUP(\"Durian\", A1:B3, 2, FALSE)", ws)
	if err != nil {
		t.Fatalf("VLOOKUP exact not found: %v", err)
	}
	if r != cells_foss.ErrorValue(cells_foss.ErrNA) {
		t.Errorf("VLOOKUP exact not found = %v, want #N/A", r)
	}
}
