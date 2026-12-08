package cells_foss_test

import (
	"errors"
	"math"
	"testing"
	"time"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// calc is a shorthand for evaluating a formula on ws and failing on error.
func calc(t *testing.T, ws *cells_foss.Worksheet, formula string) interface{} {
	t.Helper()
	v, err := cells_foss.CalculateFormula(formula, ws)
	if err != nil {
		t.Fatalf("CalculateFormula(%q): %v", formula, err)
	}
	return v
}

// assertCalc checks that a formula evaluates to want (compared with ==).
func assertCalc(t *testing.T, ws *cells_foss.Worksheet, formula string, want interface{}) {
	t.Helper()
	got := calc(t, ws, formula)
	if got != want {
		t.Errorf("%s = %#v, want %#v", formula, got, want)
	}
}

// assertCalcErr checks that a formula fails with a *FormulaError.
func assertCalcErr(t *testing.T, ws *cells_foss.Worksheet, formula string) {
	t.Helper()
	v, err := cells_foss.CalculateFormula(formula, ws)
	if err == nil {
		t.Fatalf("%s = %#v, want an error", formula, v)
	}
	var fe *cells_foss.FormulaError
	if !errors.As(err, &fe) {
		t.Errorf("%s: got %T (%v), want *FormulaError", formula, err, err)
	}
}

// newFuncSheet returns a worksheet populated with a small fixture:
//
//	A1=10 A2=20 A3=30   (numbers)
//	B1="x" B2="y" B3="x" (tags)
//	C1=5  C2=7  C3=9    (values)
//	D1=ErrDiv0          (error value)
func newFuncSheet(t *testing.T) *cells_foss.Worksheet {
	t.Helper()
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	c := ws.Cells()
	mustSet := func(ref string, v interface{}) {
		if err := c.Set(ref, v); err != nil {
			t.Fatalf("Set(%s): %v", ref, err)
		}
	}
	mustSet("A1", 10.0)
	mustSet("A2", 20.0)
	mustSet("A3", 30.0)
	mustSet("B1", "x")
	mustSet("B2", "y")
	mustSet("B3", "x")
	mustSet("C1", 5.0)
	mustSet("C2", 7.0)
	mustSet("C3", 9.0)
	mustSet("D1", cells_foss.ErrDiv0)
	mustSet("E1", "  padded   text  ")
	mustSet("E2", "Hello World")
	mustSet("E3", "a-b-c")
	return ws
}

func TestExtFunc_CriteriaAggregation(t *testing.T) {
	ws := newFuncSheet(t)

	// SUMIF: with and without a sum range.
	assertCalc(t, ws, `SUMIF(B1:B3,"x",A1:A3)`, 40.0)
	assertCalc(t, ws, `SUMIF(A1:A3,">15")`, 50.0)
	// Excel anchors sum_range at its top-left cell and then covers the
	// shape of the criteria range, so A3 contributes even though the
	// sum_range text is shorter.
	assertCalc(t, ws, `SUMIF(A1:A3,">15",A1:A2)`, 50.0)
	assertCalc(t, ws, `SUMIF(A1:A3,">100")`, 0.0)
	// A criteria cell reference works like COUNTIF's.
	assertCalc(t, ws, `SUMIF(A1:A3,A2)`, 20.0)

	// AVERAGEIF: #DIV/0! when nothing matches.
	assertCalc(t, ws, `AVERAGEIF(A1:A3,">15")`, 25.0)
	assertCalc(t, ws, `AVERAGEIF(B1:B3,"x",A1:A3)`, 20.0)
	assertCalc(t, ws, `AVERAGEIF(A1:A3,">100")`, cells_foss.ErrDiv0)

	// COUNTIFS / SUMIFS / AVERAGEIFS with multiple pairs.
	assertCalc(t, ws, `COUNTIFS(A1:A3,">=20",C1:C3,"<8")`, 1.0)
	assertCalc(t, ws, `SUMIFS(C1:C3,A1:A3,">=20")`, 16.0)
	assertCalc(t, ws, `SUMIFS(C1:C3,A1:A3,">100")`, 0.0)
	assertCalc(t, ws, `AVERAGEIFS(C1:C3,A1:A3,">=20")`, 8.0)
	assertCalc(t, ws, `AVERAGEIFS(C1:C3,A1:A3,">100")`, cells_foss.ErrDiv0)

	// MAXIFS / MINIFS: no matches yield 0, like Excel.
	assertCalc(t, ws, `MAXIFS(C1:C3,A1:A3,">=20")`, 9.0)
	assertCalc(t, ws, `MINIFS(C1:C3,A1:A3,">=20")`, 7.0)
	assertCalc(t, ws, `MAXIFS(C1:C3,A1:A3,">100")`, 0.0)
	assertCalc(t, ws, `MINIFS(C1:C3,A1:A3,">100")`, 0.0)

	// Dimension mismatch across pairs is #VALUE!, like Excel.
	assertCalc(t, ws, `COUNTIFS(A1:A3,">0",C1:C2,">0")`, cells_foss.ErrValue)
	assertCalc(t, ws, `SUMIFS(C1:C2,A1:A3,">0")`, cells_foss.ErrValue)

	// Wildcard criteria keep working through the shared criteria engine.
	assertCalc(t, ws, `COUNTIFS(B1:B3,"x*")`, 2.0)
}

func TestExtFunc_ErrorPropagation(t *testing.T) {
	ws := newFuncSheet(t)

	// An error value inside the summed range propagates.
	assertCalc(t, ws, `SUMIF(A1:A3,">=0",D1:D1)`, cells_foss.ErrDiv0)
	// ... as it does through the criteria ranges' aligned values.
	assertCalc(t, ws, `SUMIFS(D1:D1,A1:A1,">=0")`, cells_foss.ErrDiv0)
	assertCalc(t, ws, `MAXIFS(D1:D1,A1:A1,">=0")`, cells_foss.ErrDiv0)
	assertCalc(t, ws, `AVERAGEIFS(D1:D1,A1:A1,">=0")`, cells_foss.ErrDiv0)
	// An error operand of SUMPRODUCT propagates.
	assertCalc(t, ws, `SUMPRODUCT(D1:D1,A1:A1)`, cells_foss.ErrDiv0)
	// Scalar math/text functions propagate error arguments.
	assertCalc(t, ws, `INT(D1)`, cells_foss.ErrDiv0)
	assertCalc(t, ws, `MOD(D1,3)`, cells_foss.ErrDiv0)
	assertCalc(t, ws, `TRIM(D1)`, cells_foss.ErrDiv0)
	assertCalc(t, ws, `VALUE(D1)`, cells_foss.ErrDiv0)
	assertCalc(t, ws, `TEXT(D1,"0")`, cells_foss.ErrDiv0)
}

func TestExtFunc_Logic(t *testing.T) {
	ws := newFuncSheet(t)

	assertCalc(t, ws, `IFERROR(1/0,"fallback")`, "fallback")
	assertCalc(t, ws, `IFERROR(10/2,"fallback")`, 5.0)
	assertCalc(t, ws, `IFERROR(D1,"safe")`, "safe")
	// IFNA only catches #N/A: other errors pass through.
	assertCalc(t, ws, `IFNA(D1,"safe")`, cells_foss.ErrDiv0)
	assertCalc(t, ws, `IFNA(VLOOKUP("zz",B1:B3,1,FALSE),"missing")`, "missing")
	assertCalc(t, ws, `IFNA(7,"missing")`, 7.0)

	assertCalc(t, ws, `IFS(A1>100,"big",A1>15,"medium",TRUE,"small")`, "small")
	assertCalc(t, ws, `IFS(A1>100,"big",A1>5,"medium")`, "medium")
	assertCalc(t, ws, `IFS(A1>100,"big")`, cells_foss.ErrNA)
	// An error condition propagates.
	assertCalc(t, ws, `IFS(D1>1,"x")`, cells_foss.ErrDiv0)

	// Argument-count failures surface as *FormulaError.
	assertCalcErr(t, ws, `IFERROR(1)`)
	assertCalcErr(t, ws, `IFS(TRUE)`)
}

func TestExtFunc_Math(t *testing.T) {
	ws := newFuncSheet(t)

	assertCalc(t, ws, `INT(4.7)`, 4.0)
	assertCalc(t, ws, `INT(-4.2)`, -5.0)
	assertCalc(t, ws, `INT(A1/3)`, 3.0)

	// MOD takes the sign of the divisor, like Excel.
	assertCalc(t, ws, `MOD(7,3)`, 1.0)
	assertCalc(t, ws, `MOD(-7,3)`, 2.0)
	assertCalc(t, ws, `MOD(7,-3)`, -2.0)
	assertCalc(t, ws, `MOD(-7,-3)`, -1.0)
	assertCalc(t, ws, `MOD(7,0)`, cells_foss.ErrDiv0)

	// SUMPRODUCT: element-wise products, dimension mismatch is #VALUE!,
	// non-numeric entries count as 0.
	assertCalc(t, ws, `SUMPRODUCT(A1:A3,C1:C3)`, 10*5.0+20*7+30*9)
	assertCalc(t, ws, `SUMPRODUCT(A1:A3)`, 60.0)
	assertCalc(t, ws, `SUMPRODUCT(A1:A3,B1:B3)`, 0.0) // text rows contribute 0
	assertCalc(t, ws, `SUMPRODUCT(A1:A3,C1:C2)`, cells_foss.ErrValue)

	// Non-numeric scalar arguments are #VALUE!, like Excel.
	assertCalc(t, ws, `INT("abc")`, cells_foss.ErrValue)
	assertCalc(t, ws, `MOD("abc",2)`, cells_foss.ErrValue)
}

func TestExtFunc_Text(t *testing.T) {
	ws := newFuncSheet(t)

	assertCalc(t, ws, `TRIM(E1)`, "padded text")
	assertCalc(t, ws, `TRIM("   ")`, "")

	assertCalc(t, ws, `SUBSTITUTE(E3,"-","+")`, "a+b+c")
	assertCalc(t, ws, `SUBSTITUTE("aaa","a","b")`, "bbb")
	assertCalc(t, ws, `SUBSTITUTE(E3,"-","+",2)`, "a-b+c")
	assertCalc(t, ws, `SUBSTITUTE(E3,"x","y")`, "a-b-c") // no match: unchanged
	assertCalc(t, ws, `SUBSTITUTE(E3,"","y")`, "a-b-c")  // empty old: unchanged
	assertCalc(t, ws, `SUBSTITUTE(E3,"-","+",0)`, cells_foss.ErrValue)

	// FIND: case-sensitive, 1-based.
	assertCalc(t, ws, `FIND("o",E2)`, 5.0)
	assertCalc(t, ws, `FIND("W",E2)`, 7.0)
	assertCalc(t, ws, `FIND("w",E2)`, cells_foss.ErrValue) // case-sensitive miss
	assertCalc(t, ws, `FIND("l",E2,4)`, 4.0)
	assertCalc(t, ws, `FIND("",E2)`, 1.0)
	assertCalc(t, ws, `FIND("z",E2)`, cells_foss.ErrValue)

	// SEARCH: case-insensitive with ? and * wildcards.
	assertCalc(t, ws, `SEARCH("w",E2)`, 7.0)
	assertCalc(t, ws, `SEARCH("?o",E2)`, 4.0)
	assertCalc(t, ws, `SEARCH("l*o",E2)`, 3.0)
	assertCalc(t, ws, `SEARCH("WORLD",E2,7)`, 7.0)
	assertCalc(t, ws, `SEARCH("xyz",E2)`, cells_foss.ErrValue)

	assertCalc(t, ws, `REPT("ab",3)`, "ababab")
	assertCalc(t, ws, `REPT("ab",0)`, "")
	assertCalc(t, ws, `REPT("ab",-1)`, cells_foss.ErrValue)
	assertCalc(t, ws, `REPT("ab",20000)`, cells_foss.ErrValue) // 40000 > 32767
	assertCalc(t, ws, `REPT("",40000)`, "")                    // empty text stays empty

	assertCalc(t, ws, `VALUE("$1,234.50")`, 1234.5)
	assertCalc(t, ws, `VALUE(" 42 ")`, 42.0)
	assertCalc(t, ws, `VALUE("50%")`, 0.5)
	assertCalc(t, ws, `VALUE("-7.5")`, -7.5)
	assertCalc(t, ws, `VALUE("abc")`, cells_foss.ErrValue)
	assertCalc(t, ws, `VALUE("")`, cells_foss.ErrValue)
	assertCalc(t, ws, `VALUE(TRUE)`, cells_foss.ErrValue)

	assertCalc(t, ws, `EXACT("abc","abc")`, true)
	assertCalc(t, ws, `EXACT("abc","ABC")`, false)

	assertCalc(t, ws, `CONCATENATE("a","b","c")`, "abc")
	assertCalc(t, ws, `CONCATENATE(A1,"x")`, "10x")
}

func TestExtFunc_DateTime(t *testing.T) {
	ws := newFuncSheet(t)

	// DATE normalizes out-of-range components, like Excel.
	assertCalc(t, ws, `DATE(2020,1,15)`, 43845.0)
	assertCalc(t, ws, `DATE(2020,13,1)`, 44197.0) // 2021-01-01
	assertCalc(t, ws, `DATE(2020,1,0)`, 43830.0)  // 2019-12-31
	assertCalc(t, ws, `DATE(99,1,1)`, 36161.0)    // years 0..1899 map to 1900..3699
	// Out-of-bounds years are #NUM!.
	assertCalc(t, ws, `DATE(-1,1,1)`, cells_foss.ErrNum)
	assertCalc(t, ws, `DATE(10000,1,1)`, cells_foss.ErrNum)
	// A result before 1900-01-01 or after 9999-12-31 is #NUM!.
	assertCalc(t, ws, `DATE(9999,12,31)`, 2958465.0)
	assertCalc(t, ws, `DATE(9999,12,32)`, cells_foss.ErrNum)

	// Serial 43845.5 is 2020-01-15 12:00:00.
	assertCalc(t, ws, `YEAR(43845)`, 2020.0)
	assertCalc(t, ws, `MONTH(43845)`, 1.0)
	assertCalc(t, ws, `DAY(43845)`, 15.0)
	assertCalc(t, ws, `HOUR(43845.5)`, 12.0)
	assertCalc(t, ws, `MINUTE(43845.5)`, 0.0)
	assertCalc(t, ws, `SECOND(43845.5)`, 0.0)
	// The library rejects serials below 61 (1900 leap-year bug policy).
	assertCalc(t, ws, `YEAR(10)`, cells_foss.ErrNum)
	assertCalc(t, ws, `YEAR(-5)`, cells_foss.ErrNum)

	// TODAY/NOW track the wall clock; accept a one-day boundary crossing.
	todaySerial, err := cells_foss.TimeToSerial(time.Now())
	if err != nil {
		t.Fatalf("TimeToSerial: %v", err)
	}
	v := calc(t, ws, `TODAY()`)
	f, ok := v.(float64)
	if !ok {
		t.Fatalf("TODAY() = %#v, want float64", v)
	}
	if math.Abs(f-math.Floor(todaySerial)) > 1 {
		t.Errorf("TODAY() = %v, want ~%v", f, math.Floor(todaySerial))
	}
	if f != math.Floor(f) {
		t.Errorf("TODAY() = %v, want a whole-day serial", f)
	}
	v = calc(t, ws, `NOW()`)
	n, ok := v.(float64)
	if !ok {
		t.Fatalf("NOW() = %#v, want float64", v)
	}
	if n < math.Floor(todaySerial)-1 || n > todaySerial+1 {
		t.Errorf("NOW() = %v, want ~%v", n, todaySerial)
	}
}

func TestExtFunc_Text_Formatting(t *testing.T) {
	ws := newFuncSheet(t)

	cases := []struct {
		formula string
		want    string
	}{
		{`TEXT(1234.5678,"General")`, "1234.5678"},
		{`TEXT(1234.5678,"0")`, "1235"},
		{`TEXT(1234.5,"0")`, "1235"}, // half away from zero
		{`TEXT(-1234.5,"0")`, "-1235"},
		{`TEXT(1234.5678,"0.0")`, "1234.6"},
		{`TEXT(1234.5678,"0.00")`, "1234.57"},
		{`TEXT(1234567,"#,##0")`, "1,234,567"},
		{`TEXT(1234.5,"#,##0.00")`, "1,234.50"},
		{`TEXT(-1234567,"#,##0")`, "-1,234,567"},
		{`TEXT(0.1234,"0%")`, "12%"},
		{`TEXT(0.12345,"0.00%")`, "12.35%"},
		{`TEXT(1234,"$#,##0")`, "$1,234"},
		{`TEXT(1234.567,"$#,##0.00")`, "$1,234.57"},
		{`TEXT(-1234,"$#,##0")`, "-$1,234"},
		{`TEXT(43845,"yyyy-mm-dd")`, "2020-01-15"},
		{`TEXT(43845,"mm-dd-yy")`, "01-15-20"},
		{`TEXT(43845.75,"h:mm AM/PM")`, "6:00 PM"},
		{`TEXT(43845.5,"h:mm AM/PM")`, "12:00 PM"},
		{`TEXT(43845.25,"h:mm")`, "6:00"},
		{`TEXT(43845.5,"mm:ss")`, "00:00"},
		{`TEXT(43845.5+1/2880,"mm:ss")`, "00:30"}, // 12:00:30
		{`TEXT(1.5,"[h]:mm:ss")`, "36:00:00"},
		{`TEXT(43845.5,"[h]:mm:ss")`, "1052292:00:00"},
		// Format codes compare case-insensitively.
		{`TEXT(43845,"YYYY-MM-DD")`, "2020-01-15"},
		{`TEXT(1234.5678,"GENERAL")`, "1234.5678"},
		// Cell references and expressions work as the value argument.
		{`TEXT(A1,"0.00")`, "10.00"},
		{`TEXT(A1/A2,"0%")`, "50%"},
	}
	for _, tc := range cases {
		assertCalc(t, ws, tc.formula, tc.want)
	}

	// Unsupported codes are rejected with a *FormulaError.
	_, err := cells_foss.CalculateFormula(`TEXT(5,"#,##0.000")`, ws)
	var fe *cells_foss.FormulaError
	if !errors.As(err, &fe) {
		t.Fatalf("unsupported TEXT code: got %T (%v), want *FormulaError", err, err)
	}

	// Non-numeric text is #VALUE!; a non-convertible serial is #NUM!.
	assertCalc(t, ws, `TEXT("abc","0")`, cells_foss.ErrValue)
	assertCalc(t, ws, `TEXT(10,"yyyy-mm-dd")`, cells_foss.ErrNum) // serial < 61
}
