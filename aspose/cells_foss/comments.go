package cells_foss

import (
	"archive/zip"
	"encoding/xml"
	"fmt"
	"strings"
)

// Comment is a cell note (what modern Excel calls a "note"; stored in the
// legacy comments part). Comments round-trip through save/load: unchanged
// comments parts are preserved verbatim, and sheets whose comments were
// edited through the API regenerate both the comments part and its
// vmlDrawing companion.
type Comment struct {
	// Ref is the A1 reference of the cell carrying the comment.
	Ref string

	// Author is the display name of the comment's author.
	Author string

	// Text is the plain-text content. Rich-text runs in loaded files are
	// flattened to their concatenated text.
	Text string

	// ws is the owning worksheet, used by SetText/SetAuthor to mark the
	// comments dirty so the save regenerates the comments part.
	ws *Worksheet
}

// SetText replaces the comment's text and marks the owning sheet's
// comments dirty so the change is persisted on save.
func (c *Comment) SetText(text string) {
	c.Text = text
	c.markDirty()
}

// SetAuthor replaces the comment's author and marks the owning sheet's
// comments dirty so the change is persisted on save.
func (c *Comment) SetAuthor(author string) {
	c.Author = author
	c.markDirty()
}

func (c *Comment) markDirty() {
	if c.ws == nil {
		return
	}
	c.ws.commentsDirty = true
	c.ws.Modified = true
	if c.ws.cells != nil && c.ws.cells.wb != nil {
		c.ws.cells.wb.Modified = true
	}
}

// AddComment attaches a note to a cell. Excel allows one comment per cell;
// adding a second on the same reference returns an error. The author may
// be empty.
func (ws *Worksheet) AddComment(ref, author, text string) (*Comment, error) {
	norm, err := normalizeCellRef(ref)
	if err != nil {
		return nil, err
	}
	for _, c := range ws.Comments {
		if c != nil && strings.EqualFold(c.Ref, norm) {
			return nil, fmt.Errorf("cells_foss: cell %s already has a comment", norm)
		}
	}
	c := &Comment{Ref: norm, Author: author, Text: text, ws: ws}
	ws.Comments = append(ws.Comments, c)
	c.markDirty()
	return c, nil
}

// GetComment returns the comment anchored at the given reference, or nil.
func (ws *Worksheet) GetComment(ref string) *Comment {
	norm, err := normalizeCellRef(ref)
	if err != nil {
		return nil
	}
	for _, c := range ws.Comments {
		if c != nil && strings.EqualFold(c.Ref, norm) {
			return c
		}
	}
	return nil
}

// RemoveComment deletes the comment at the given reference and marks the
// sheet's comments dirty. An error is returned when the cell carries no
// comment.
func (ws *Worksheet) RemoveComment(ref string) error {
	norm, err := normalizeCellRef(ref)
	if err != nil {
		return err
	}
	for i, c := range ws.Comments {
		if c != nil && strings.EqualFold(c.Ref, norm) {
			ws.Comments = append(ws.Comments[:i], ws.Comments[i+1:]...)
			ws.commentsDirty = true
			ws.Modified = true
			if ws.cells != nil && ws.cells.wb != nil {
				ws.cells.wb.Modified = true
			}
			return nil
		}
	}
	return fmt.Errorf("cells_foss: cell %s has no comment", norm)
}

// ---------------------------------------------------------------------------
// Loading
// ---------------------------------------------------------------------------

// xmlComments decodes a xl/comments/commentsN.xml part.
type xmlComments struct {
	Authors struct {
		Author []string `xml:"author"`
	} `xml:"authors"`
	CommentList struct {
		Comments []xmlCommentEntry `xml:"comment"`
	} `xml:"commentList"`
}

type xmlCommentEntry struct {
	Ref      string `xml:"ref,attr"`
	AuthorID int    `xml:"authorId,attr"`
	Text     xmlSI  `xml:"text"`
}

// loadComments parses the comments part referenced by the sheet's
// relationships (captured earlier as an unmodeled rel) into the model.
// The authors list is kept so regenerated parts preserve author ids.
// A missing or unparsable comments part leaves the sheet without
// comments — the raw parts are still preserved verbatim on save.
func loadComments(ws *Worksheet, zr *zip.Reader) {
	for _, rel := range ws.unmodeledRels {
		if !strings.HasSuffix(rel.typ, "/comments") {
			continue
		}
		raw, err := readZipFile(zr, rel.target)
		if err != nil {
			return
		}
		var xc xmlComments
		if err := xml.Unmarshal(raw, &xc); err != nil {
			return
		}
		ws.commentsPartPath = rel.target
		ws.commentAuthors = append([]string(nil), xc.Authors.Author...)
		for _, e := range xc.CommentList.Comments {
			author := ""
			if e.AuthorID >= 0 && e.AuthorID < len(ws.commentAuthors) {
				author = ws.commentAuthors[e.AuthorID]
			}
			ws.Comments = append(ws.Comments, &Comment{
				Ref:    canonicalLoadedRef(e.Ref),
				Author: author,
				Text:   resolveSIText(e.Text),
				ws:     ws,
			})
		}
		return
	}
}

// ---------------------------------------------------------------------------
// Saving
// ---------------------------------------------------------------------------

// generateCommentsXML renders a comments part from the model. Loaded
// authors keep their positions; new authors are appended.
func generateCommentsXML(comments []*Comment, loadedAuthors []string) (string, []string) {
	authors := append([]string(nil), loadedAuthors...)
	authorID := make(map[string]int, len(authors))
	for i, a := range authors {
		if _, ok := authorID[a]; !ok {
			authorID[a] = i
		}
	}
	var b strings.Builder
	b.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n")
	b.WriteString(`<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` + "\n")
	b.WriteString("<authors>")
	for _, a := range authors {
		b.WriteString("<author>" + xmlEscape(a) + "</author>")
	}
	// Authors referenced by comments but not yet in the list are appended.
	for _, c := range comments {
		if c == nil {
			continue
		}
		if _, ok := authorID[c.Author]; !ok {
			authorID[c.Author] = len(authors)
			authors = append(authors, c.Author)
			b.WriteString("<author>" + xmlEscape(c.Author) + "</author>")
		}
	}
	b.WriteString("</authors>\n")
	fmt.Fprintf(&b, "<commentList count=\"%d\">", len(comments))
	for _, c := range comments {
		if c == nil {
			continue
		}
		id := authorID[c.Author]
		fmt.Fprintf(&b, "<comment ref=\"%s\" authorId=\"%d\"><text>", xmlEscapeAttr(c.Ref), id)
		if spaceAttr(c.Text) != "" {
			b.WriteString(`<t xml:space="preserve">` + xmlEscape(c.Text) + `</t>`)
		} else {
			b.WriteString("<t>" + xmlEscape(c.Text) + "</t>")
		}
		b.WriteString("</text></comment>")
	}
	b.WriteString("</commentList>\n</comments>")
	return b.String(), authors
}

// generateCommentsVML renders the vmlDrawing companion Excel expects for
// note-bearing sheets: one hidden note shape per comment, anchored at the
// comment's cell. Positions use the cell's 0-based row/column.
func generateCommentsVML(comments []*Comment) string {
	var b strings.Builder
	b.WriteString(`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">`)
	b.WriteString(`<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>`)
	b.WriteString(`<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">`)
	b.WriteString(`<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/>`)
	b.WriteString(`</v:shapetype>`)
	for i, c := range comments {
		if c == nil {
			continue
		}
		col, row := 0, 0
		if colName, r, ok := parseA1CellRef(c.Ref); ok {
			col = colToNum(colName)
			row = r - 1
		}
		left := col*64 + 10
		top := row*20 + 5
		fmt.Fprintf(&b,
			`<v:shape id="note_%d" type="#_x0000_t202" style="position:absolute;margin-left:%dpt;margin-top:%dpt;width:96pt;height:56pt;z-index:%d;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">`,
			i+1, left, top, i+1)
		b.WriteString(`<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>`)
		b.WriteString(`<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox>`)
		b.WriteString(`<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>`)
		fmt.Fprintf(&b, `<x:Anchor>%d,15,%d,8,%d,90,%d,86</x:Anchor>`, col, row, col+2, row+4)
		b.WriteString(`<x:AutoFill>False</x:AutoFill>`)
		fmt.Fprintf(&b, `<x:Row>%d</x:Row><x:Column>%d</x:Column>`, row, col)
		b.WriteString(`</x:ClientData></v:shape>`)
	}
	b.WriteString(`</xml>`)
	return b.String()
}
