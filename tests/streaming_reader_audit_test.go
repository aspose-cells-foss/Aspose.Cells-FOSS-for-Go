package cells_foss_test

import (
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// TestStreamingReader_ImplicitCellRefs covers P1-9: ECMA-376 makes the r
// attribute optional — a cell without one occupies the column after its
// predecessor within the row.
func TestStreamingReader_ImplicitCellRefs(t *testing.T) {
	sheetXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>1</v></c><c><v>2</v></c><c><v>3</v></c></row>
    <row r="2"><c><v>4</v></c><c r="D2"><v>5</v></c><c><v>6</v></c></row>
  </sheetData>
</worksheet>`

	dir := t.TempDir()
	p := filepath.Join(dir, "implicit.xlsx")
	if err := cells_foss.WriteTestXLSX(p, sheetXML, ""); err != nil {
		t.Fatalf("WriteTestXLSX: %v", err)
	}

	sr := cells_foss.NewStreamingReader(p)
	rows := map[int]map[string]string{}
	err := sr.ProcessRows("", func(rowIdx int, cells map[string]string) error {
		rows[rowIdx] = cells
		return nil
	})
	if err != nil {
		t.Fatalf("ProcessRows: %v", err)
	}

	wantRow1 := map[string]string{"A1": "1", "B1": "2", "C1": "3"}
	wantRow2 := map[string]string{"A2": "4", "D2": "5", "E2": "6"}
	for ref, want := range wantRow1 {
		if rows[1][ref] != want {
			t.Errorf("row 1 %s = %q, want %q (row: %v)", ref, rows[1][ref], want, rows[1])
		}
	}
	if len(rows[1]) != len(wantRow1) {
		t.Errorf("row 1 = %v, want %v", rows[1], wantRow1)
	}
	for ref, want := range wantRow2 {
		if rows[2][ref] != want {
			t.Errorf("row 2 %s = %q, want %q (row: %v)", ref, rows[2][ref], want, rows[2])
		}
	}
	if len(rows[2]) != len(wantRow2) {
		t.Errorf("row 2 = %v, want %v", rows[2], wantRow2)
	}

	// Column filtering must still work when refs are implicit: the skipped
	// cells advance the implicit column counter.
	sr2 := cells_foss.NewStreamingReader(p)
	var filtered map[string]string
	err = sr2.ProcessRowsWithColumns("", []string{"C"}, func(rowIdx int, cells map[string]string) error {
		if rowIdx == 1 {
			filtered = cells
		}
		return nil
	})
	if err != nil {
		t.Fatalf("ProcessRowsWithColumns: %v", err)
	}
	if len(filtered) != 1 || filtered["C1"] != "3" {
		t.Errorf("filtered row 1 = %v, want {C1:3}", filtered)
	}
}

// TestStreamingReader_ImplicitRowNumbers covers P1-9: a row without an r
// attribute is numbered as the row after its predecessor, not by the count
// of rows seen — a row following <row r="5"> must be reported as 6.
func TestStreamingReader_ImplicitRowNumbers(t *testing.T) {
	sheetXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="5"><c r="A5"><v>5</v></c></row>
    <row><c r="A6"><v>6</v></c></row>
    <row><c><v>7</v></c></row>
  </sheetData>
</worksheet>`

	dir := t.TempDir()
	p := filepath.Join(dir, "implicitrows.xlsx")
	if err := cells_foss.WriteTestXLSX(p, sheetXML, ""); err != nil {
		t.Fatalf("WriteTestXLSX: %v", err)
	}

	sr := cells_foss.NewStreamingReader(p)
	var gotIdx []int
	rows := map[int]map[string]string{}
	err := sr.ProcessRows("", func(rowIdx int, cells map[string]string) error {
		gotIdx = append(gotIdx, rowIdx)
		rows[rowIdx] = cells
		return nil
	})
	if err != nil {
		t.Fatalf("ProcessRows: %v", err)
	}

	wantIdx := []int{5, 6, 7}
	if len(gotIdx) != len(wantIdx) {
		t.Fatalf("row indices = %v, want %v", gotIdx, wantIdx)
	}
	for i := range wantIdx {
		if gotIdx[i] != wantIdx[i] {
			t.Errorf("row indices = %v, want %v", gotIdx, wantIdx)
			break
		}
	}
	// The third row has neither a row number nor cell refs: both are implicit.
	if rows[7]["A7"] != "7" {
		t.Errorf("row 7 = %v, want {A7:7}", rows[7])
	}
	if rows[6]["A6"] != "6" {
		t.Errorf("row 6 = %v, want {A6:6}", rows[6])
	}
}

// TestStreamingReader_SharedStringOutOfRange covers P1-9: a t="s" index
// beyond the shared-string table is a file error, not a value.
func TestStreamingReader_SharedStringOutOfRange(t *testing.T) {
	ssXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si><t>Apple</t></si>
</sst>`
	sheetXML := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>7</v></c></row>
  </sheetData>
</worksheet>`

	dir := t.TempDir()
	p := filepath.Join(dir, "badsst.xlsx")
	if err := cells_foss.WriteTestXLSX(p, sheetXML, ssXML); err != nil {
		t.Fatalf("WriteTestXLSX: %v", err)
	}

	sr := cells_foss.NewStreamingReader(p)
	err := sr.ProcessRows("", func(_ int, _ map[string]string) error { return nil })
	if err == nil {
		t.Fatal("out-of-range shared string index should produce an error")
	}
	if !strings.Contains(err.Error(), "shared string") {
		t.Errorf("error = %v, want it to mention the shared string index", err)
	}

	// A valid index still resolves.
	sheetOK := strings.Replace(sheetXML, `<c r="B1" t="s"><v>7</v></c>`, `<c r="B1" t="s"><v>0</v></c>`, 1)
	p2 := filepath.Join(dir, "oksst.xlsx")
	if err := cells_foss.WriteTestXLSX(p2, sheetOK, ssXML); err != nil {
		t.Fatalf("WriteTestXLSX: %v", err)
	}
	var got map[string]string
	err = cells_foss.NewStreamingReader(p2).ProcessRows("", func(_ int, cells map[string]string) error {
		got = cells
		return nil
	})
	if err != nil {
		t.Fatalf("ProcessRows: %v", err)
	}
	if got["A1"] != "Apple" || got["B1"] != "Apple" {
		t.Errorf("row = %v, want A1=Apple B1=Apple", got)
	}
}
