package cells_foss_test

import (
	"errors"
	"math"
	"strings"
	"testing"
	"time"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// TestFormula_WholeSheetRangeIsSparse covers P0-1: a range spanning the
// full grid must iterate the populated cells, not every coordinate, and
// references outside the grid must be rejected.
func TestFormula_WholeSheetRangeIsSparse(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 1.0)
	ws.Cells().Set("B2", 2.0)
	ws.Cells().Set("C3", 3.0)

	start := time.Now()
	r, err := cells_foss.CalculateFormula("SUM(A1:XFD1048576)", ws)
	elapsed := time.Since(start)
	if err != nil {
		t.Fatalf("whole-sheet SUM: %v", err)
	}
	if r != 6.0 {
		t.Errorf("whole-sheet SUM = %v, want 6", r)
	}
	if elapsed > 5*time.Second {
		t.Errorf("whole-sheet SUM took %v, want well under a second", elapsed)
	}

	// The same bound applies to functions resolving raw cells.
	if _, err := cells_foss.CalculateFormula("COUNTIF(A1:XFD1048576, 2)", ws); err != nil {
		t.Errorf("whole-sheet COUNTIF: %v", err)
	}
	if _, err := cells_foss.CalculateFormula(`CONCAT(A1:XFD1048576)`, ws); err != nil {
		t.Errorf("whole-sheet CONCAT: %v", err)
	}

	// Out-of-grid references are rejected with InvalidRefError.
	badRanges := []string{
		"SUM(A1:XFE1)",          // column 16385
		"SUM(A1:A1048577)",      // row 1048577
		"SUM(ZZZ1:A2)",          // column 18278, out of bounds on the start side
		"COUNTIF(ZZZZ1:A2,1)",   // unguarded letters reach rangeBounds here
		"VLOOKUP(1,ZZZZ1:A2,2)", // ... and here
	}
	for _, f := range badRanges {
		_, err := cells_foss.CalculateFormula(f, ws)
		var ire *cells_foss.InvalidRefError
		if err == nil {
			t.Errorf("%s should fail on the out-of-grid reference", f)
		} else if !errors.As(err, &ire) {
			t.Errorf("%s: got %T (%v), want *InvalidRefError", f, err, err)
		}
	}

	// Boundary references themselves stay valid.
	if _, err := cells_foss.CalculateFormula("SUM(XFD1048576:XFD1048576)", ws); err != nil {
		t.Errorf("corner range should be valid: %v", err)
	}
}

// TestFormula_LengthAndNestingLimits covers P0-2: Excel's documented
// formula limits are enforced up front so pathological input fails fast.
func TestFormula_LengthAndNestingLimits(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 1.0)

	deep := strings.Repeat("SUM(", 1000) + "1" + strings.Repeat(")", 1000)
	if n := len(deep); n >= 8192 {
		t.Fatalf("test formula should stay under the length limit (%d)", n)
	}
	start := time.Now()
	_, err := cells_foss.CalculateFormula(deep, ws)
	if elapsed := time.Since(start); elapsed > 5*time.Second {
		t.Errorf("deeply nested formula took %v to reject, want immediate", elapsed)
	}
	var fe *cells_foss.FormulaError
	if !errors.As(err, &fe) {
		t.Fatalf("1000 nested SUMs: got %T (%v), want *FormulaError", err, err)
	}
	if !strings.Contains(fe.Reason, "nesting") {
		t.Errorf("nesting reason = %q", fe.Reason)
	}

	long := strings.Repeat("1+", 5000) + "1"
	_, err = cells_foss.CalculateFormula(long, ws)
	if !errors.As(err, &fe) {
		t.Fatalf("over-long formula: got %T (%v), want *FormulaError", err, err)
	}
	if !strings.Contains(fe.Reason, "length") {
		t.Errorf("length reason = %q", fe.Reason)
	}

	// 64 levels are allowed, 65 are not.
	ok := strings.Repeat("SUM(", 64) + "1" + strings.Repeat(")", 64)
	if r, err := cells_foss.CalculateFormula(ok, ws); err != nil || r != 1.0 {
		t.Errorf("64 nested SUMs = %v (%v), want 1", r, err)
	}
	tooDeep := strings.Repeat("SUM(", 65) + "1" + strings.Repeat(")", 65)
	if _, err := cells_foss.CalculateFormula(tooDeep, ws); err == nil {
		t.Error("65 nested SUMs should fail")
	}

	// Normal formulas are unaffected.
	if r, err := cells_foss.CalculateFormula("SUM(A1)+IF(A1>0,1,2)", ws); err != nil || r != 2.0 {
		t.Errorf("normal formula = %v (%v), want 2", r, err)
	}
}

// TestFormula_NonFiniteResults covers P0-3: overflow and NaN results in
// every arithmetic and aggregation path are the #NUM! error value.
func TestFormula_NonFiniteResults(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", math.Inf(1))
	ws.Cells().Set("A2", math.NaN())

	cases := []string{
		"1e308+1e308",
		"-1e308-1e308",
		"1e308*10",
		"1e308/1e-308",
		"-(1e308*10)",
		"SUM(1e308,1e308)",
		"AVERAGE(1e308,1e308)",
		"MAX(A1,1)",  // +Inf dominates the maximum
		"MIN(A1,A1)", // both operands are +Inf
		"SUM(A2)",    // NaN stored in a cell
		"A1+A1",      // +Inf + +Inf
	}
	for _, f := range cases {
		v, err := cells_foss.CalculateFormula(f, ws)
		if err != nil {
			t.Errorf("%s: unexpected Go error: %v", f, err)
			continue
		}
		if v != interface{}(cells_foss.ErrNum) {
			t.Errorf("%s = %v (%T), want #NUM!", f, v, v)
		}
	}

	// A zero divisor stays #DIV/0! even when the numerator is huge.
	if v, err := cells_foss.CalculateFormula("1e308/0", ws); err != nil || v != interface{}(cells_foss.ErrDiv0) {
		t.Errorf("1e308/0 = %v (%v), want #DIV/0!", v, err)
	}
	// Finite results are untouched.
	if v, err := cells_foss.CalculateFormula("1e308+1", ws); err != nil || v != 1e308+1 {
		t.Errorf("1e308+1 = %v (%v), want finite", v, err)
	}
}

// TestFormula_VLOOKUPAuditScenario covers P1-4: sheet-qualified tables
// resolve against the named sheet, range_lookup defaults to TRUE, and a
// miss yields the #N/A value.
func TestFormula_VLOOKUPAuditScenario(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	data, err := wb.AddWorksheet("Data")
	if err != nil {
		t.Fatalf("AddWorksheet: %v", err)
	}
	ws.Cells().Set("B1", 1.0)
	ws.Cells().Set("C1", 999.0) // decoy: the old buggy scan found this
	data.Cells().Set("A1", 1.0)
	data.Cells().Set("B1", 111.0)

	r, err := cells_foss.CalculateFormula("VLOOKUP(1,Data!A1:B2,2)", ws)
	if err != nil {
		t.Fatalf("VLOOKUP: %v", err)
	}
	if r != 111.0 {
		t.Errorf("VLOOKUP(1,Data!A1:B2,2) = %v, want 111 from the Data sheet", r)
	}

	// Approximate match on ascending data: largest value <= lookup wins.
	data.Cells().Set("A10", 5.0)
	data.Cells().Set("A11", 10.0)
	data.Cells().Set("A12", 15.0)
	data.Cells().Set("B10", 50.0)
	data.Cells().Set("B11", 100.0)
	data.Cells().Set("B12", 150.0)

	approx := []struct {
		formula string
		want    interface{}
	}{
		{"VLOOKUP(12,Data!A10:B12,2)", 100.0},                  // between 10 and 15
		{"VLOOKUP(12,Data!A10:B12,2,TRUE)", 100.0},             // explicit TRUE
		{"VLOOKUP(15,Data!A10:B12,2)", 150.0},                  // exact hit wins
		{"VLOOKUP(20,Data!A10:B12,2)", 150.0},                  // past the last row
		{"VLOOKUP(2,Data!A10:B12,2)", cells_foss.ErrNA},        // below the first row
		{"VLOOKUP(12,Data!A10:B12,2,FALSE)", cells_foss.ErrNA}, // exact miss
		{"VLOOKUP(10,Data!A10:B12,2,FALSE)", 100.0},            // exact hit
		{"VLOOKUP(10,Data!A10:B12,2,0)", 100.0},                // 0 means FALSE
		{"VLOOKUP(12,Data!A10:B12,2,1)", 100.0},                // 1 means TRUE
	}
	for _, tc := range approx {
		got, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: unexpected Go error: %v", tc.formula, err)
			continue
		}
		if got != tc.want {
			t.Errorf("%s = %v (%T), want %v", tc.formula, got, got, tc.want)
		}
	}

	// Text lookups are case-insensitive.
	data.Cells().Set("D1", "Apple")
	data.Cells().Set("E1", "red")
	data.Cells().Set("D2", "Banana")
	data.Cells().Set("E2", "yellow")
	if r, err := cells_foss.CalculateFormula("VLOOKUP(\"apple\",Data!D1:E2,2,FALSE)", ws); err != nil || r != "red" {
		t.Errorf("case-insensitive VLOOKUP = %v (%v), want red", r, err)
	}

	// A missing sheet in the table reference is still a Go-level error.
	_, err = cells_foss.CalculateFormula("VLOOKUP(1,Nope!A1:B2,2)", ws)
	var snf *cells_foss.SheetNotFoundError
	if !errors.As(err, &snf) {
		t.Errorf("missing sheet: got %v, want *SheetNotFoundError", err)
	}
}

// TestFormula_AggregationErrorPropagation covers P1-5: errors in direct
// (non-range) arguments propagate instead of being dropped.
func TestFormula_AggregationErrorPropagation(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("Z1", cells_foss.ErrDiv0)
	ws.Cells().Set("B1", 5.0)

	errorCases := []struct {
		formula string
		want    cells_foss.ErrorValue
	}{
		{"SUM(1/0,5)", cells_foss.ErrDiv0},
		{"SUM(5,1/0)", cells_foss.ErrDiv0},
		{"SUM(Z1,5)", cells_foss.ErrDiv0},
		{"AVERAGE(Z1,2)", cells_foss.ErrDiv0},
		{"MAX(Z1,2)", cells_foss.ErrDiv0},
		{"MIN(2,Z1)", cells_foss.ErrDiv0},
		{"COUNT(Z1)", cells_foss.ErrDiv0},
	}
	for _, tc := range errorCases {
		got, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: unexpected Go error: %v", tc.formula, err)
			continue
		}
		if got != interface{}(tc.want) {
			t.Errorf("%s = %v (%T), want %v", tc.formula, got, got, tc.want)
		}
	}

	// A missing sheet in a direct argument is a Go-level failure, matching
	// the range form SUM(Nope!A1:A2).
	for _, f := range []string{"SUM(Nope!A1,5)", "SUM(Nope!A1:A2)"} {
		_, err := cells_foss.CalculateFormula(f, ws)
		var snf *cells_foss.SheetNotFoundError
		if !errors.As(err, &snf) {
			t.Errorf("%s: got %v, want *SheetNotFoundError", f, err)
		}
	}

	// A missing (empty) cell reference still contributes nothing.
	if r, err := cells_foss.CalculateFormula("SUM(Z99,5)", ws); err != nil || r != 5.0 {
		t.Errorf("SUM(Z99,5) = %v (%v), want 5", r, err)
	}
	// Text arguments are still skipped.
	if r, err := cells_foss.CalculateFormula(`SUM("text",5)`, ws); err != nil || r != 5.0 {
		t.Errorf(`SUM("text",5) = %v (%v), want 5`, r, err)
	}
	if r, err := cells_foss.CalculateFormula("SUM(B1)+1", ws); err != nil || r != 6.0 {
		t.Errorf("SUM(B1)+1 = %v (%v), want 6", r, err)
	}
}

// TestFormula_ConditionQuotedOperators covers P1-6: operators inside
// string literals must not split the condition.
func TestFormula_ConditionQuotedOperators(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("C1", "x>y")
	ws.Cells().Set("D1", "a<b")
	ws.Cells().Set("E1", "p=q")

	cases := []struct {
		formula string
		want    interface{}
	}{
		{`IF(C1="x>y",1,2)`, 1.0},
		{`IF(D1="a<b",1,2)`, 1.0},
		{`IF(E1="p=q",1,2)`, 1.0},
		{`IF(C1="x<y",1,2)`, 2.0},
		{`IF(AND(C1="x>y",D1="a<b"),"both","none")`, "both"},
	}
	for _, tc := range cases {
		got, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: %v", tc.formula, err)
			continue
		}
		if got != tc.want {
			t.Errorf("%s = %v, want %v", tc.formula, got, tc.want)
		}
	}
}

// TestFormula_ComparisonSemantics covers P1-7: case-insensitive text
// equality, Excel's type ordering, and COUNTIF wildcards and reference
// criteria.
func TestFormula_ComparisonSemantics(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", "YES")
	ws.Cells().Set("F1", "Apple")
	ws.Cells().Set("F2", "Banana")
	ws.Cells().Set("G1", "x")
	ws.Cells().Set("H1", "a*b")

	// Text equality is case-insensitive, like Excel.
	if r, err := cells_foss.CalculateFormula(`IF(A1="yes",1,2)`, ws); err != nil || r != 1.0 {
		t.Errorf(`IF(A1="yes") = %v (%v), want 1`, r, err)
	}
	if r, err := cells_foss.CalculateFormula(`"YES"="yes"`, ws); err != nil || r != true {
		t.Errorf(`"YES"="yes" = %v (%v), want true`, r, err)
	}

	// Excel type ordering: number < text < logical < error.
	ordering := []struct {
		formula string
		want    interface{}
	}{
		{`IF(100<"99",1,2)`, 1.0},   // any number sorts below any text
		{`IF("99"<100,1,2)`, 2.0},   // ... and text above numbers
		{`IF(TRUE>"zzz",1,2)`, 1.0}, // logicals sort above text
		{`IF(TRUE>9e99,1,2)`, 1.0},  // ... and above numbers
	}
	for _, tc := range ordering {
		got, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: %v", tc.formula, err)
			continue
		}
		if got != tc.want {
			t.Errorf("%s = %v, want %v", tc.formula, got, tc.want)
		}
	}

	// COUNTIF: case-insensitive text, wildcards with ~ escaping, and cell
	// reference criteria.
	ws.Cells().Set("E1", "Apple")
	countif := []struct {
		formula string
		want    float64
	}{
		{`COUNTIF(F1:F2,"apple")`, 1},   // case-insensitive
		{`COUNTIF(F1:F2,"a*")`, 1},      // star wildcard
		{`COUNTIF(F1:F2,"*ana")`, 1},    // leading star
		{`COUNTIF(F1:F2,"?????")`, 1},   // question marks: only "Apple" has 5 chars
		{`COUNTIF(G1:G1,"?")`, 1},       // single-character wildcard
		{`COUNTIF(G1:G1,"x")`, 1},       // literal still matches
		{`COUNTIF(H1:H1,"a~*b")`, 1},    // escaped star matches a literal one
		{`COUNTIF(H1:H1,"a*b")`, 1},     // unescaped star also spans "a*b"
		{`COUNTIF(F1:F2,E1)`, 1},        // criterion is a cell reference
		{`COUNTIF(F1:F2,">Banana")`, 0}, // text comparison, case-insensitive
		{`COUNTIF(F1:F2,"<>apple")`, 1}, // negated case-insensitive match
	}
	for _, tc := range countif {
		got, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: %v", tc.formula, err)
			continue
		}
		if got != tc.want {
			t.Errorf("%s = %v, want %v", tc.formula, got, tc.want)
		}
	}

	// Numeric COUNTIF keeps its coercion of numeric-looking text.
	ws.Cells().Set("J1", 5.0)
	ws.Cells().Set("J2", "5")
	ws.Cells().Set("J3", "five")
	if got, err := cells_foss.CalculateFormula(`COUNTIF(J1:J3,5)`, ws); err != nil || got != 2.0 {
		t.Errorf("COUNTIF numeric coercion = %v (%v), want 2", got, err)
	}
	if got, err := cells_foss.CalculateFormula(`COUNTIF(J1:J3,">4")`, ws); err != nil || got != 2.0 {
		t.Errorf("COUNTIF >4 = %v (%v), want 2", got, err)
	}
}

// TestFormula_ROUND_ExcelSemantics covers P1-8: Excel normalizes to 15
// significant digits and rounds half away from zero on the decimal form.
func TestFormula_ROUND_ExcelSemantics(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 1.005)

	cases := []struct {
		formula string
		want    float64
	}{
		{"ROUND(1.005,2)", 1.01},   // float-naive rounding gave 1
		{"ROUND(A1,2)", 1.01},      // same value through a cell
		{"ROUND(2.675,2)", 2.68},   // classic float trap
		{"ROUND(0.5,0)", 1},        // half away from zero
		{"ROUND(-0.5,0)", -1},      // ... in both directions
		{"ROUND(2.5,0)", 3},        // not banker's rounding
		{"ROUND(-1.005,2)", -1.01}, // negative magnitude
		{"ROUND(1234.5678,-2)", 1200},
		{"ROUND(1234.5678,2)", 1234.57},
		{"ROUND(3.14159,3)", 3.142},
		{"ROUND(5,2)", 5},
	}
	for _, tc := range cases {
		got, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: %v", tc.formula, err)
			continue
		}
		if got != tc.want {
			t.Errorf("%s = %v, want %v", tc.formula, got, tc.want)
		}
	}
}

// TestFormula_FormulaErrorType covers P2-12: engine failures are reported
// as *FormulaError and errors.As matches them, while the specific typed
// errors keep flowing through.
func TestFormula_FormulaErrorType(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 1.0)

	cases := []struct {
		formula    string
		wantReason string
	}{
		{"FOO(1)", "unsupported function"},
		{"SUM(", "unbalanced parentheses"},
		{"1++", "unexpected end of expression"},
		{"IF(A1)", "IF requires"},
		{"ROUND(A1)", "ROUND requires exactly 2 arguments"},
		{strings.Repeat("SUM(", 100) + "1" + strings.Repeat(")", 100), "nesting"},
	}
	for _, tc := range cases {
		_, err := cells_foss.CalculateFormula(tc.formula, ws)
		var fe *cells_foss.FormulaError
		if !errors.As(err, &fe) {
			t.Errorf("%q: got %T (%v), want *FormulaError", tc.formula, err, err)
			continue
		}
		if !strings.Contains(fe.Reason, tc.wantReason) {
			t.Errorf("%q: Reason = %q, want it to mention %q", tc.formula, fe.Reason, tc.wantReason)
		}
		if fe.Formula != tc.formula {
			t.Errorf("%q: Formula field = %q", tc.formula, fe.Formula)
		}
	}

	// Specific error types are preserved for errors.As.
	_, err := cells_foss.CalculateFormula("Nope!A1", ws)
	var snf *cells_foss.SheetNotFoundError
	if !errors.As(err, &snf) {
		t.Errorf("missing sheet: got %T (%v), want *SheetNotFoundError", err, err)
	}
	_, err = cells_foss.CalculateFormula("Z99", ws)
	var cnf *cells_foss.CellNotFoundError
	if !errors.As(err, &cnf) {
		t.Errorf("missing cell: got %T (%v), want *CellNotFoundError", err, err)
	}
	_, err = cells_foss.CalculateFormula("SUM(A1:XFE1)", ws)
	var ire *cells_foss.InvalidRefError
	if !errors.As(err, &ire) {
		t.Errorf("out-of-grid range: got %T (%v), want *InvalidRefError", err, err)
	}
}

// TestFormula_TopLevelComparisons covers P2-13: comparison operators are
// valid outside IF/AND/OR/NOT and yield bool results.
func TestFormula_TopLevelComparisons(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 10.0)
	ws.Cells().Set("A2", 4.0)
	ws.Cells().Set("B1", "yes")

	cases := []struct {
		formula string
		want    bool
	}{
		{"1>2", false},
		{"2>1", true},
		{"1=1", true},
		{"1<>2", true},
		{"2<=2", true},
		{"3>=4", false},
		{"A1>5", true},
		{"A1=10", true},
		{"A2<A1", true},
		{`B1="YES"`, true}, // case-insensitive, consistent with IF
		{"SUM(A1:A2)>13", true},
		{"SUM(A1:A2)>14", false},
		{"(A1>A2)=TRUE", true},
	}
	for _, tc := range cases {
		got, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: %v", tc.formula, err)
			continue
		}
		if b, ok := got.(bool); !ok || b != tc.want {
			t.Errorf("%s = %v (%T), want %v", tc.formula, got, got, tc.want)
		}
	}
}

// TestFormula_NumberToTextNormalization covers P2-14: numbers convert to
// text with 15-significant-digit normalization, like Excel.
func TestFormula_NumberToTextNormalization(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 0.1)
	ws.Cells().Set("A2", 0.2)

	cases := []struct {
		formula string
		want    string
	}{
		{"CONCAT(0.1+0.2)", "0.3"}, // shortest form would be 0.30000000000000004
		{`(0.1+0.2)&""`, "0.3"},
		{"CONCAT(A1+A2)", "0.3"},
		{"CONCAT(1.5)", "1.5"},
		{`CONCAT("v=",5)`, "v=5"},
		{`(1e6)&""`, "1000000"},
	}
	for _, tc := range cases {
		got, err := cells_foss.CalculateFormula(tc.formula, ws)
		if err != nil {
			t.Errorf("%s: %v", tc.formula, err)
			continue
		}
		if got != tc.want {
			t.Errorf("%s = %q, want %q", tc.formula, got, tc.want)
		}
	}
}
