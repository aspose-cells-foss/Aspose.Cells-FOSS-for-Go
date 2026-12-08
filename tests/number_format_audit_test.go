package cells_foss_test

import (
	"archive/zip"
	"math"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"testing"
	"time"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// writeStyledXLSX builds a minimal .xlsx whose styles.xml references the
// given built-in numFmtIds through cellXfs entries, without declaring any
// custom <numFmts> — exactly how Excel writes built-in formats.
func writeStyledXLSX(t *testing.T, path string, numFmtIDs []int) {
	t.Helper()

	var xfs strings.Builder
	xfs.WriteString(`<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>`)
	for _, id := range numFmtIDs {
		xfs.WriteString(`<xf numFmtId="` + strconv.Itoa(id) + `" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>`)
	}

	styles := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="` + strconv.Itoa(len(numFmtIDs)+1) + `">` + xfs.String() + `</cellXfs>
</styleSheet>`

	var row strings.Builder
	row.WriteString(`<row r="1">`)
	for i := range numFmtIDs {
		ref := string(rune('A'+i)) + "1"
		row.WriteString(`<c r="` + ref + `" s="` + strconv.Itoa(i+1) + `"><v>45000</v></c>`)
	}
	row.WriteString(`</row>`)
	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>` + row.String() + `</sheetData>
</worksheet>`

	f, err := os.Create(path)
	if err != nil {
		t.Fatalf("Create: %v", err)
	}
	defer f.Close()
	w := zip.NewWriter(f)
	entries := map[string]string{
		"[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`,
		"_rels/.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
		"xl/workbook.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
		"xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
		"xl/styles.xml":            styles,
		"xl/worksheets/sheet1.xml": sheet,
	}
	for _, name := range []string{"[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/worksheets/sheet1.xml"} {
		fw, err := w.Create(name)
		if err != nil {
			t.Fatalf("Create(%s): %v", name, err)
		}
		if _, err := fw.Write([]byte(entries[name])); err != nil {
			t.Fatalf("Write(%s): %v", name, err)
		}
	}
	if err := w.Close(); err != nil {
		t.Fatalf("zip Close: %v", err)
	}
}

// TestNumberFormat_BuiltinIDTableComplete covers P1-10: date, time,
// scientific and fraction built-in ids must survive load -> modify -> save
// instead of silently resetting to General.
func TestNumberFormat_BuiltinIDTableComplete(t *testing.T) {
	want := map[string]string{
		"A1": "d-mmm-yy",   // id 15
		"B1": "0.00E+00",   // id 11
		"C1": "# ?/?",      // id 12
		"D1": "h:mm AM/PM", // id 18
		"E1": "mmm-yy",     // id 17
		"F1": "[h]:mm:ss",  // id 46
		"G1": "#,##0.00",   // id 4
		"H1": "0.00%",      // id 10
	}
	ids := []int{15, 11, 12, 18, 17, 46, 4, 10}

	dir := t.TempDir()
	p := filepath.Join(dir, "builtin.xlsx")
	writeStyledXLSX(t, p, ids)

	wb, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	ws := wb.Worksheets[0]
	for ref, code := range want {
		c, err := ws.Cells().Get(ref)
		if err != nil {
			t.Fatalf("Get(%s): %v", ref, err)
		}
		st := c.GetStyle()
		if st == nil || st.NumberFormat != code {
			got := ""
			if st != nil {
				got = st.NumberFormat
			}
			t.Errorf("%s: loaded NumberFormat = %q, want %q", ref, got, code)
		}
	}

	// Modify the workbook so the saver regenerates styles.xml, then check
	// the built-in ids are written back instead of custom <numFmts> or 0.
	ws.Cells().Set("A2", "changed")
	p2 := filepath.Join(dir, "resaved.xlsx")
	if err := wb.Save(p2); err != nil {
		t.Fatalf("Save: %v", err)
	}
	styles, err := cells_foss.ReadTestZipEntry(p2, "xl/styles.xml")
	if err != nil {
		t.Fatalf("read styles.xml: %v", err)
	}
	for _, id := range ids {
		attr := `numFmtId="` + strconv.Itoa(id) + `"`
		if !strings.Contains(string(styles), attr) {
			t.Errorf("regenerated styles.xml missing %s:\n%s", attr, styles)
		}
	}
	if strings.Contains(string(styles), "<numFmts") {
		t.Errorf("built-in ids must not be written as custom <numFmts>:\n%s", styles)
	}

	wb2, err := cells_foss.LoadWorkbook(p2)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	for ref, code := range want {
		c, err := wb2.Worksheets[0].Cells().Get(ref)
		if err != nil {
			t.Fatalf("reload Get(%s): %v", ref, err)
		}
		if st := c.GetStyle(); st == nil || st.NumberFormat != code {
			got := ""
			if st != nil {
				got = st.NumberFormat
			}
			t.Errorf("%s: NumberFormat after re-save = %q, want %q", ref, got, code)
		}
	}
	if got := mustGet(t, wb2.Worksheets[0], "A2").AsString(); got != "changed" {
		t.Errorf("A2 after re-save = %q, want %q", got, "changed")
	}
}

// TestSerialToTime_Guards covers P2-11: non-finite and out-of-range serials
// are rejected before conversion, and a fraction rounding into year 10000
// is rejected instead of breaking the documented round trip.
func TestSerialToTime_Guards(t *testing.T) {
	bad := []float64{
		math.Inf(1),
		math.Inf(-1),
		math.NaN(),
		1e300,
		-1e300,
		2958465.9999999, // rolls past 9999-12-31 23:59:59 into year 10000
		2958466,
		60.999,
	}
	for _, serial := range bad {
		tm, err := cells_foss.SerialToTime(serial)
		if err == nil {
			t.Errorf("SerialToTime(%v) = %s, want an error", serial, tm)
			continue
		}
		if !tm.IsZero() {
			t.Errorf("SerialToTime(%v) returned %s alongside the error", serial, tm)
		}
	}

	// Valid boundary serials still convert.
	good := []struct {
		serial float64
		want   time.Time
	}{
		{61, time.Date(1900, 3, 1, 0, 0, 0, 0, time.UTC)},
		{2958465, time.Date(9999, 12, 31, 0, 0, 0, 0, time.UTC)},
		{2958465.5, time.Date(9999, 12, 31, 12, 0, 0, 0, time.UTC)},
	}
	for _, tc := range good {
		got, err := cells_foss.SerialToTime(tc.serial)
		if err != nil {
			t.Errorf("SerialToTime(%v): %v", tc.serial, err)
			continue
		}
		if !got.Equal(tc.want) {
			t.Errorf("SerialToTime(%v) = %s, want %s", tc.serial, got, tc.want)
		}
	}

	// The documented round trip holds at the last representable second.
	last := time.Date(9999, 12, 31, 23, 59, 59, 0, time.UTC)
	serial, err := cells_foss.TimeToSerial(last)
	if err != nil {
		t.Fatalf("TimeToSerial: %v", err)
	}
	back, err := cells_foss.SerialToTime(serial)
	if err != nil {
		t.Fatalf("SerialToTime(%v): %v", serial, err)
	}
	if !back.Equal(last) {
		t.Errorf("round trip = %s, want %s", back, last)
	}
}
