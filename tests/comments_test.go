package cells_foss_test

import (
	"path/filepath"
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

func TestCommentsCreateSaveLoad(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", "hello")

	c1, err := ws.AddComment("A1", "Alice", "first note")
	if err != nil {
		t.Fatalf("AddComment: %v", err)
	}
	if c1.Ref != "A1" {
		t.Errorf("comment ref = %q", c1.Ref)
	}
	if _, err := ws.AddComment("a1", "Bob", "dup"); err == nil {
		t.Error("duplicate comment on same cell must be rejected")
	}
	if _, err := ws.AddComment("!!", "Bob", "bad ref"); err == nil {
		t.Error("invalid ref must be rejected")
	}
	if _, err := ws.AddComment("C3", "", "no author"); err != nil {
		t.Fatalf("AddComment without author: %v", err)
	}
	if ws.GetComment("$A$1") != c1 {
		t.Error("GetComment must normalize refs")
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "comments.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}

	// The package carries a comments part, a vml companion, the sheet
	// element, and matching relationships and content types.
	var commentsPart, vmlPart string
	for _, name := range listZipEntries(t, p) {
		switch {
		case strings.HasPrefix(name, "xl/comments/"):
			commentsPart = name
		case strings.HasPrefix(name, "xl/drawings/vmlDrawing"):
			vmlPart = name
		}
	}
	if commentsPart == "" || vmlPart == "" {
		t.Fatalf("missing comments (%q) or vml (%q) part", commentsPart, vmlPart)
	}
	commentsRaw := string(readZipEntry(t, p, commentsPart))
	for _, want := range []string{"<author>Alice</author>", "first note", `ref="A1"`, `ref="C3"`, "no author"} {
		if !strings.Contains(commentsRaw, want) {
			t.Errorf("comments part missing %q:\n%s", want, commentsRaw)
		}
	}
	vmlRaw := string(readZipEntry(t, p, vmlPart))
	if !strings.Contains(vmlRaw, "ObjectType=\"Note\"") || !strings.Contains(vmlRaw, "<x:Row>0</x:Row>") {
		t.Errorf("vml missing note shapes:\n%s", vmlRaw)
	}
	sheetRaw := string(readZipEntry(t, p, "xl/worksheets/sheet1.xml"))
	if !strings.Contains(sheetRaw, "<legacyDrawing") {
		t.Errorf("sheet missing legacyDrawing:\n%s", sheetRaw)
	}
	relsRaw := string(readZipEntry(t, p, "xl/worksheets/_rels/sheet1.xml.rels"))
	if !strings.Contains(relsRaw, "/comments") || !strings.Contains(relsRaw, "/vmlDrawing") {
		t.Errorf("sheet rels missing comments/vml:\n%s", relsRaw)
	}
	ctRaw := string(readZipEntry(t, p, "[Content_Types].xml"))
	if !strings.Contains(ctRaw, "comments+xml") || !strings.Contains(ctRaw, `Extension="vml"`) {
		t.Errorf("content types missing declarations:\n%s", ctRaw)
	}

	// Reload: the model round-trips.
	loaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	lws := loaded.Worksheets[0]
	if len(lws.Comments) != 2 {
		t.Fatalf("loaded comments = %d, want 2", len(lws.Comments))
	}
	lc := lws.GetComment("A1")
	if lc == nil || lc.Author != "Alice" || lc.Text != "first note" {
		t.Errorf("loaded A1 comment = %+v", lc)
	}

	// Editing another cell keeps the comments parts preserved verbatim.
	lws.Cells().Set("D9", "x")
	p2 := filepath.Join(dir, "out2.xlsx")
	if err := loaded.Save(p2); err != nil {
		t.Fatalf("Save 2: %v", err)
	}
	comments2 := string(readZipEntry(t, p2, commentsPart))
	if comments2 != commentsRaw {
		t.Error("untouched comments part should be byte-identical")
	}
}

func TestCommentsEditLoadedFile(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 1)
	ws.AddComment("A1", "Alice", "original")
	ws.AddComment("B2", "Bob", "second")
	dir := t.TempDir()
	p := filepath.Join(dir, "base.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}

	loaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	lws := loaded.Worksheets[0]

	// Edit one comment, remove another, add a third.
	lws.GetComment("A1").SetText("updated text")
	if err := lws.RemoveComment("B2"); err != nil {
		t.Fatalf("RemoveComment: %v", err)
	}
	if err := lws.RemoveComment("Z9"); err == nil {
		t.Error("RemoveComment for missing cell must error")
	}
	if _, err := lws.AddComment("C3", "Carol", "new note"); err != nil {
		t.Fatalf("AddComment: %v", err)
	}

	p2 := filepath.Join(dir, "edited.xlsx")
	if err := loaded.Save(p2); err != nil {
		t.Fatalf("Save 2: %v", err)
	}
	var commentsPart string
	for _, name := range listZipEntries(t, p2) {
		if strings.HasPrefix(name, "xl/comments/") {
			commentsPart = name
		}
	}
	raw := string(readZipEntry(t, p2, commentsPart))
	if !strings.Contains(raw, "updated text") || !strings.Contains(raw, "new note") {
		t.Errorf("edited comments missing:\n%s", raw)
	}
	if strings.Contains(raw, "second") {
		t.Errorf("removed comment still present:\n%s", raw)
	}
	// Original authors keep their positions; Carol is appended.
	ai := strings.Index(raw, "<author>Alice</author>")
	bi := strings.Index(raw, "<author>Bob</author>")
	ci := strings.Index(raw, "<author>Carol</author>")
	if !(ai >= 0 && bi > ai && ci > bi) {
		t.Errorf("author order wrong:\n%s", raw)
	}
	// The vml companion was regenerated with shapes only for live comments.
	var vmlPart string
	for _, name := range listZipEntries(t, p2) {
		if strings.HasPrefix(name, "xl/drawings/vmlDrawing") {
			vmlPart = name
		}
	}
	vml := string(readZipEntry(t, p2, vmlPart))
	if strings.Count(vml, "ObjectType=\"Note\"") != 2 {
		t.Errorf("vml note shapes = %d, want 2:\n%s", strings.Count(vml, "ObjectType=\"Note\""), vml)
	}

	// Reload again — the edited state round-trips.
	reloaded, err := cells_foss.LoadWorkbook(p2)
	if err != nil {
		t.Fatalf("reload 2: %v", err)
	}
	rws := reloaded.Worksheets[0]
	if len(rws.Comments) != 2 {
		t.Fatalf("reloaded comments = %d, want 2", len(rws.Comments))
	}
	if c := rws.GetComment("A1"); c == nil || c.Text != "updated text" || c.Author != "Alice" {
		t.Errorf("reloaded A1 = %+v", c)
	}
	if c := rws.GetComment("C3"); c == nil || c.Author != "Carol" {
		t.Errorf("reloaded C3 = %+v", c)
	}
	if rws.GetComment("B2") != nil {
		t.Error("B2 comment should be gone")
	}
}

func TestCommentsRemovedEntirely(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 1)
	ws.AddComment("A1", "Alice", "bye soon")
	dir := t.TempDir()
	p := filepath.Join(dir, "c.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	loaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	if err := loaded.Worksheets[0].RemoveComment("A1"); err != nil {
		t.Fatalf("RemoveComment: %v", err)
	}
	loaded.Worksheets[0].Cells().Set("B1", 2)
	p2 := filepath.Join(dir, "removed.xlsx")
	if err := loaded.Save(p2); err != nil {
		t.Fatalf("Save 2: %v", err)
	}
	for _, name := range listZipEntries(t, p2) {
		if strings.HasPrefix(name, "xl/comments/") {
			t.Errorf("comments part should be gone, found %s", name)
		}
	}
	sheetRaw := string(readZipEntry(t, p2, "xl/worksheets/sheet1.xml"))
	if strings.Contains(sheetRaw, "legacyDrawing") {
		t.Errorf("legacyDrawing should be gone:\n%s", sheetRaw)
	}
	if _, err := cells_foss.LoadWorkbook(p2); err != nil {
		t.Fatalf("reload after removal: %v", err)
	}
}

func TestCommentsShiftWithRowOps(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", "h")
	ws.Cells().Set("A2", "v")
	ws.AddComment("A2", "Alice", "on row 2")

	if err := ws.InsertRow(2); err != nil {
		t.Fatalf("InsertRow: %v", err)
	}
	if ws.GetComment("A3") == nil {
		t.Error("comment should have moved to A3")
	}
	if err := ws.DeleteRow(1); err != nil {
		t.Fatalf("DeleteRow: %v", err)
	}
	if ws.GetComment("A2") == nil {
		t.Error("comment should have moved back to A2")
	}

	dir := t.TempDir()
	p := filepath.Join(dir, "shift.xlsx")
	if err := wb.Save(p); err != nil {
		t.Fatalf("Save: %v", err)
	}
	loaded, err := cells_foss.LoadWorkbook(p)
	if err != nil {
		t.Fatalf("reload: %v", err)
	}
	if c := loaded.Worksheets[0].GetComment("A2"); c == nil || c.Text != "on row 2" {
		t.Errorf("reloaded shifted comment = %+v", c)
	}
}
