package cells_foss_test

import (
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// TestStyleExtendedFieldsRoundTrip covers the Tier-1 style model
// enrichment: underline, strikeout, vertical alignment, indent, text
// rotation, shrink-to-fit, per-side border styles/colors, and fill
// background colors must survive a save/load cycle through the API model
// (previously they existed only inside preserved raw styles.xml entries).
func TestStyleExtendedFieldsRoundTrip(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", "styled")

	st := cells_foss.NewStyle()
	st.Font.Bold = true
	st.Font.Underline = "double"
	st.Font.Strikeout = true
	st.Font.VertAlign = "superscript"
	st.Alignment = &cells_foss.Alignment{
		Horizontal:   cells_foss.AlignLeft,
		Indent:       2,
		TextRotation: 45,
		ShrinkToFit:  true,
	}
	st.Fill = &cells_foss.Fill{Type: "lightGrid", Color: "FFFF0000", BgColor: "FF00FF00"}
	st.Border = &cells_foss.Border{
		Sides: &cells_foss.BorderSides{
			Left: cells_foss.BorderSide{Style: "medium", Color: "FF0000FF"},
			Top:  cells_foss.BorderSide{Style: "dashed"},
		},
	}

	c, err := ws.Cells().Get("A1")
	if err != nil {
		t.Fatalf("Get A1: %v", err)
	}
	if err := c.SetStyle(st); err != nil {
		t.Fatalf("SetStyle: %v", err)
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "style.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}

	stylesRaw := string(readZipEntry(t, p, "xl/styles.xml"))
	for _, want := range []string{
		`<u val="double">`,
		`<strike>`,
		`<vertAlign val="superscript">`,
		`indent="2"`,
		`textRotation="45"`,
		`shrinkToFit="1"`,
		`patternType="lightGrid"`,
		`rgb="FF00FF00"`,
		`style="medium"`,
		`style="dashed"`,
		`rgb="FF0000FF"`,
	} {
		if !strings.Contains(stylesRaw, want) {
			t.Errorf("styles.xml missing %q:\n%s", want, stylesRaw)
		}
	}

	reloaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	rc, err := reloaded.Worksheets[0].Cells().Get("A1")
	if err != nil {
		t.Fatalf("reload Get: %v", err)
	}
	got := rc.GetStyle()
	if got == nil {
		t.Fatal("reloaded style is nil")
	}
	if got.Font == nil || got.Font.Underline != "double" || !got.Font.Strikeout ||
		got.Font.VertAlign != "superscript" || !got.Font.Bold {
		t.Errorf("reloaded font = %+v", got.Font)
	}
	if got.Alignment == nil || got.Alignment.Indent != 2 || got.Alignment.TextRotation != 45 ||
		!got.Alignment.ShrinkToFit || got.Alignment.Horizontal != "left" {
		t.Errorf("reloaded alignment = %+v", got.Alignment)
	}
	if got.Fill == nil || got.Fill.Type != "lightGrid" || got.Fill.Color != "FFFF0000" ||
		got.Fill.BgColor != "FF00FF00" {
		t.Errorf("reloaded fill = %+v", got.Fill)
	}
	if got.Border == nil || got.Border.Sides == nil {
		t.Fatalf("reloaded border = %+v", got.Border)
	}
	if got.Border.Sides.Left.Style != "medium" || got.Border.Sides.Left.Color != "FF0000FF" {
		t.Errorf("reloaded left side = %+v", got.Border.Sides.Left)
	}
	if got.Border.Sides.Top.Style != "dashed" {
		t.Errorf("reloaded top side = %+v", got.Border.Sides.Top)
	}
	if !got.Border.Left || !got.Border.Top || got.Border.Right || got.Border.Bottom {
		t.Errorf("reloaded border bools = %+v", got.Border)
	}
	if got.Border.Color != "FF0000FF" {
		t.Errorf("legacy Border.Color = %q, want first coloured side", got.Border.Color)
	}
}

// TestStyleExtendedFieldsDoNotMergeDistinctStyles guards the dedup keys:
// two styles differing only in an extended field must not collapse into
// one cellXfs entry.
func TestStyleExtendedFieldsDoNotMergeDistinctStyles(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	plain := cells_foss.NewStyle()
	underlined := cells_foss.NewStyle()
	underlined.Font.Underline = "single"

	ws.Cells().Set("A1", "plain")
	ws.Cells().Set("A2", "underlined")
	c1, _ := ws.Cells().Get("A1")
	c2, _ := ws.Cells().Get("A2")
	c1.SetStyle(plain)
	c2.SetStyle(underlined)
	if c1.StyleID == c2.StyleID {
		t.Error("styles differing only by underline were deduplicated")
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "dedup.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	stylesRaw := string(readZipEntry(t, p, "xl/styles.xml"))
	if !strings.Contains(stylesRaw, `<u val="single">`) {
		t.Errorf("underline lost:\n%s", stylesRaw)
	}
}
