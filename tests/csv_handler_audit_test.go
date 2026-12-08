package cells_foss_test

import (
	"os"
	"path/filepath"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// TestCSV_NonFiniteFieldsStayText covers P0-3: strconv.ParseFloat accepts
// "NaN", "+Inf" and "-Inf", but those must not become float cell values —
// they would serialize as invalid sheet XML.
func TestCSV_NonFiniteFieldsStayText(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	data := [][]string{{"NaN", "+Inf", "-Inf", "Inf", "1e400", "3.14", "-0.5"}}
	if err := ws.FromCSV(data, ','); err != nil {
		t.Fatalf("FromCSV: %v", err)
	}

	get := func(ref string) interface{} {
		c, err := ws.Cells().Get(ref)
		if err != nil {
			t.Fatalf("Get(%s): %v", ref, err)
		}
		return c.Value
	}

	for _, ref := range []string{"A1", "B1", "C1", "D1", "E1"} {
		if v, ok := get(ref).(string); !ok {
			t.Errorf("%s = %#v, want the original text (non-finite floats must not be stored)", ref, v)
		}
	}
	if v := get("F1"); v != 3.14 {
		t.Errorf("F1 = %#v, want float64(3.14)", v)
	}
	if v := get("G1"); v != -0.5 {
		t.Errorf("G1 = %#v, want float64(-0.5)", v)
	}
}

// TestCSV_RaggedRowsImport covers P2-15: rows with fewer fields than the
// header must import instead of aborting the whole file.
func TestCSV_RaggedRowsImport(t *testing.T) {
	dir := t.TempDir()
	p := filepath.Join(dir, "ragged.csv")
	if err := os.WriteFile(p, []byte("a,b,c\r\n1,2\r\n"), 0o644); err != nil {
		t.Fatalf("WriteFile: %v", err)
	}

	wb := cells_foss.NewWorkbook()
	if err := wb.ImportFromCSV(p, "Ragged", ','); err != nil {
		t.Fatalf("ImportFromCSV on ragged rows: %v", err)
	}
	ws := wb.Worksheets[len(wb.Worksheets)-1]

	want := map[string]interface{}{"A1": "a", "B1": "b", "C1": "c", "A2": float64(1), "B2": float64(2)}
	for ref, expect := range want {
		c, err := ws.Cells().Get(ref)
		if err != nil {
			t.Errorf("Get(%s): %v", ref, err)
			continue
		}
		if c.Value != expect {
			t.Errorf("%s = %#v, want %#v", ref, c.Value, expect)
		}
	}
	if _, err := ws.Cells().Get("C2"); err == nil {
		t.Error("C2 should not exist: the short row has no third field")
	}

	// Longer-than-header rows import too.
	p2 := filepath.Join(dir, "long.csv")
	if err := os.WriteFile(p2, []byte("a,b\n1,2,3\n"), 0o644); err != nil {
		t.Fatalf("WriteFile: %v", err)
	}
	wb2 := cells_foss.NewWorkbook()
	if err := wb2.ImportFromCSV(p2, "Long", ','); err != nil {
		t.Fatalf("ImportFromCSV on a long row: %v", err)
	}
	ws2 := wb2.Worksheets[len(wb2.Worksheets)-1]
	if c, err := ws2.Cells().Get("C2"); err != nil || c.Value != float64(3) {
		t.Errorf("C2 = %v (%v), want float64(3)", c, err)
	}
}
