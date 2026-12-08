package cells_foss_test

import (
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

func pageLayoutPackage(t *testing.T, path string) {
	t.Helper()
	sheet := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetPr/>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<sheetProtection password="9F42" sheet="1" selectLockedCells="0" formatCells="1"/>
<printOptions horizontalCentered="1"/>
<pageMargins left="0.5" right="0.5" top="1" bottom="1" header="0.3" footer="0.3"/>
<pageSetup paperSize="9" orientation="landscape" r:id="rId3"/>
</worksheet>`
	sheetRels := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="` + testRelsNS + `">
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../printerSettings/printerSettings1.bin"/>
</Relationships>`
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
<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`
	writeTestPackage(t, path, map[string][]byte{
		"[Content_Types].xml":                     []byte(contentTypes),
		"_rels/.rels":                             []byte(testRootRels),
		"xl/workbook.xml":                         []byte(workbook),
		"xl/_rels/workbook.xml.rels":              []byte(workbookRels),
		"xl/worksheets/sheet1.xml":                []byte(sheet),
		"xl/worksheets/_rels/sheet1.xml.rels":     []byte(sheetRels),
		"xl/printerSettings/printerSettings1.bin": []byte{9, 9},
	})
}

func TestPageLayoutModelLoadAndEdit(t *testing.T) {
	dir := t.TempDir()
	src := filepath.Join(dir, "page.xlsx")
	pageLayoutPackage(t, src)

	wb, err := cells_foss.LoadWorkbook(src)
	if err != nil {
		t.Fatalf("LoadWorkbook: %v", err)
	}
	ws := wb.Worksheets[0]

	// Read access to the modeled settings.
	if ws.PageSetup == nil || ws.PageSetup.Orientation != "landscape" || ws.PageSetup.PaperSize != 9 {
		t.Errorf("PageSetup = %+v", ws.PageSetup)
	}
	if ws.PageMargins == nil || ws.PageMargins.Left != 0.5 || ws.PageMargins.Top != 1 {
		t.Errorf("PageMargins = %+v", ws.PageMargins)
	}
	if ws.PrintOptions == nil || !ws.PrintOptions.HorizontalCentered || ws.PrintOptions.GridLines {
		t.Errorf("PrintOptions = %+v", ws.PrintOptions)
	}
	if ws.Protection == nil || !ws.Protection.Sheet || ws.Protection.Password != "9F42" {
		t.Fatalf("Protection = %+v", ws.Protection)
	}
	// Schema defaults resolved: formatCells absent→true default, but here
	// explicit; selectLockedCells explicit 0.
	if !ws.Protection.FormatCells || ws.Protection.SelectLockedCells {
		t.Errorf("protection flags = %+v", ws.Protection)
	}

	// Edit the page setup through the setter: regenerated from the model,
	// keeping the printerSettings r:id; other elements stay verbatim.
	ws.SetPageSetup(&cells_foss.PageSetup{Orientation: "portrait", PaperSize: 1, Scale: 80})
	out := filepath.Join(dir, "out.xlsx")
	if err := wb.Save(out); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, out, "xl/worksheets/sheet1.xml"))
	for _, want := range []string{
		`orientation="portrait"`, `paperSize="1"`, `scale="80"`,
		`<sheetProtection`, `password="9F42"`, // untouched raw protection
		`horizontalCentered="1"`, // untouched raw printOptions
	} {
		if !strings.Contains(sheetRaw, want) {
			t.Errorf("sheet XML missing %q:\n%s", want, sheetRaw)
		}
	}
	// The printerSettings relationship survived and pageSetup points at it.
	if !strings.Contains(sheetRaw, `r:id="`) {
		t.Errorf("pageSetup lost its printerSettings r:id:\n%s", sheetRaw)
	}
	// The root element declares the relationship namespace so the raw
	// r:id prefixes are well-formed even without drawings/hyperlinks.
	if !strings.Contains(sheetRaw, `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`) {
		t.Errorf("worksheet root missing xmlns:r declaration:\n%s", sheetRaw[:strings.Index(sheetRaw, ">")+1])
	}
	relsRaw := string(readZipEntry(t, out, "xl/worksheets/_rels/sheet1.xml.rels"))
	if !strings.Contains(relsRaw, "printerSettings1.bin") {
		t.Errorf("printerSettings rel lost:\n%s", relsRaw)
	}

	// Remove protection entirely.
	ws.SetSheetProtection(nil)
	out2 := filepath.Join(dir, "out2.xlsx")
	if err := wb.Save(out2); err != nil {
		t.Fatalf("Save 2: %v", err)
	}
	sheetRaw2 := string(readZipEntry(t, out2, "xl/worksheets/sheet1.xml"))
	if strings.Contains(sheetRaw2, "sheetProtection") {
		t.Errorf("sheetProtection should be gone:\n%s", sheetRaw2)
	}
	if _, err := cells_foss.LoadWorkbook(out2); err != nil {
		t.Fatalf("reload: %v", err)
	}
}

func TestPageLayoutNewWorkbook(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 1)
	ws.SetPageSetup(&cells_foss.PageSetup{Orientation: "landscape", FitToWidth: 1, FitToHeight: 0})
	ws.SetPageMargins(&cells_foss.PageMargins{Left: 0.25, Right: 0.25, Top: 0.75, Bottom: 0.75})
	ws.SetPrintOptions(&cells_foss.PrintOptions{GridLines: true})
	ws.SetSheetProtection(&cells_foss.SheetProtection{
		Sheet:       true,
		FormatCells: false, // allow formatting cells
		Sort:        true,
	})

	dir := t.TempDir()
	p := filepath.Join(dir, "new.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	sheetRaw := string(readZipEntry(t, p, "xl/worksheets/sheet1.xml"))
	for _, want := range []string{
		`<pageSetup fitToWidth="1" orientation="landscape"/>`,
		`<pageMargins left="0.25"`,
		`<printOptions gridLines="1"/>`,
		`<sheetProtection sheet="1"`,
		`formatCells="0"`,
	} {
		if !strings.Contains(sheetRaw, want) {
			t.Errorf("sheet XML missing %q:\n%s", want, sheetRaw)
		}
	}

	// CT order: sheetProtection < printOptions < pageMargins < pageSetup.
	ip := strings.Index(sheetRaw, "<sheetProtection")
	io := strings.Index(sheetRaw, "<printOptions")
	im := strings.Index(sheetRaw, "<pageMargins")
	is := strings.Index(sheetRaw, "<pageSetup")
	if !(ip < io && io < im && im < is) {
		t.Errorf("page layout element order wrong: %d %d %d %d", ip, io, im, is)
	}

	reloaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	rws := reloaded.Worksheets[0]
	if rws.PageSetup == nil || rws.PageSetup.FitToWidth != 1 || rws.PageSetup.Orientation != "landscape" {
		t.Errorf("reloaded PageSetup = %+v", rws.PageSetup)
	}
	if rws.Protection == nil || !rws.Protection.Sheet || rws.Protection.FormatCells || !rws.Protection.Sort {
		t.Errorf("reloaded Protection = %+v", rws.Protection)
	}
}
