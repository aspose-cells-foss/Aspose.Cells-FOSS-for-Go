package cells_foss

import (
	"encoding/xml"
	"fmt"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"
)

// DefinedName is a named range or named formula in the workbook's
// <definedNames> block. Names scoped to a single sheet carry a LocalSheet
// value; workbook-wide names leave it at 0.
type DefinedName struct {
	// Name is the defined name (e.g. "TaxRate"). Excel names are
	// case-insensitive and must not look like cell references.
	Name string

	// RefersTo is the formula the name binds to, in Excel's A1 notation
	// with absolute references, e.g. "Sheet1!$A$1:$B$2" or a constant
	// like "0.19".
	RefersTo string

	// Comment is the optional documentation string shown in Excel's name
	// manager.
	Comment string

	// LocalSheet scopes the name to one worksheet: 0 (the default) means
	// the name is workbook-wide; N > 0 scopes it to Worksheets[N-1].
	LocalSheet int

	// Hidden marks the name as hidden in Excel's UI. Excel uses hidden
	// names for built-in bindings such as _xlnm.Print_Titles.
	Hidden bool

	// raw is the original <definedName> element as loaded. It is
	// re-emitted verbatim on save so unmodeled attributes survive; API
	// edits clear it so the entry is regenerated from the fields above.
	raw string
}

// SetRefersTo changes the formula a defined name binds to and marks the
// workbook modified. Editing the RefersTo field directly leaves a loaded
// entry's cached raw XML in charge of what gets saved.
func (dn *DefinedName) SetRefersTo(refersTo string, wb *Workbook) {
	dn.RefersTo = refersTo
	dn.raw = ""
	if wb != nil {
		wb.Modified = true
	}
}

// SetComment changes a defined name's comment and marks the workbook
// modified.
func (dn *DefinedName) SetComment(comment string, wb *Workbook) {
	dn.Comment = comment
	dn.raw = ""
	if wb != nil {
		wb.Modified = true
	}
}

// xmlDefinedName decodes one <definedName> element.
type xmlDefinedName struct {
	Name         string `xml:"name,attr"`
	Comment      string `xml:"comment,attr"`
	LocalSheetID *int   `xml:"localSheetId,attr"`
	Hidden       bool   `xml:"hidden,attr"`
	Value        string `xml:",chardata"`
}

// loadDefinedNames parses the <definedName> entries of a workbook part.
// Every entry keeps its original raw XML so attributes this library does
// not model survive regeneration; entries the API edits are rebuilt from
// the model instead.
func loadDefinedNames(wbRaw []byte) []*DefinedName {
	blocks := extractRawElements(wbRaw, "definedName")
	if len(blocks) == 0 {
		return nil
	}
	names := make([]*DefinedName, 0, len(blocks))
	for _, block := range blocks {
		dn := &DefinedName{raw: block}
		var x xmlDefinedName
		if xml.Unmarshal([]byte(block), &x) == nil && x.Name != "" {
			dn.Name = x.Name
			dn.RefersTo = x.Value
			dn.Comment = x.Comment
			dn.Hidden = x.Hidden
			if x.LocalSheetID != nil {
				dn.LocalSheet = *x.LocalSheetID + 1
			}
		}
		names = append(names, dn)
	}
	return names
}

// buildDefinedNamesXML renders the workbook's <definedNames> block:
// loaded entries verbatim, API-created or edited entries marshaled from
// the model. Returns "" when there is nothing to write.
func buildDefinedNamesXML(names []*DefinedName) string {
	var inner strings.Builder
	for _, dn := range names {
		if dn == nil {
			continue
		}
		if dn.raw != "" {
			inner.WriteString(dn.raw)
			continue
		}
		if dn.Name == "" {
			continue
		}
		inner.WriteString(`<definedName name="`)
		inner.WriteString(xmlEscapeAttr(dn.Name))
		inner.WriteString(`"`)
		if dn.Comment != "" {
			inner.WriteString(` comment="`)
			inner.WriteString(xmlEscapeAttr(dn.Comment))
			inner.WriteString(`"`)
		}
		if dn.LocalSheet > 0 {
			inner.WriteString(` localSheetId="`)
			inner.WriteString(strconv.Itoa(dn.LocalSheet - 1))
			inner.WriteString(`"`)
		}
		if dn.Hidden {
			inner.WriteString(` hidden="1"`)
		}
		inner.WriteString(">")
		inner.WriteString(xmlEscape(dn.RefersTo))
		inner.WriteString("</definedName>")
	}
	if inner.Len() == 0 {
		return ""
	}
	return "<definedNames>" + inner.String() + "</definedNames>"
}

// AddDefinedName appends a name to the workbook's <definedNames> block and
// marks the workbook modified so workbook.xml is regenerated on save.
//
// The name must follow Excel's rules: 1–255 characters, not starting with
// a digit, no whitespace, only letters, digits, and _ . ? \ $, it must not
// look like a cell reference ("A1", "XFD1048576", "R1C1"), must not use
// the reserved "_xlnm." prefix, and must be unique case-insensitively.
// Set LocalSheet to scope the name to a single worksheet (0, the default,
// keeps it workbook-wide).
func (wb *Workbook) AddDefinedName(dn *DefinedName) error {
	if wb == nil {
		return fmt.Errorf("cells_foss: workbook is nil")
	}
	if dn == nil || dn.Name == "" {
		return fmt.Errorf("cells_foss: defined name is nil or has no name")
	}
	if err := validateDefinedName(dn.Name); err != nil {
		return err
	}
	if wb.GetDefinedName(dn.Name) != nil {
		return fmt.Errorf("cells_foss: defined name %q already exists", dn.Name)
	}
	if dn.LocalSheet > 0 && (dn.LocalSheet-1) >= len(wb.Worksheets) {
		return fmt.Errorf("cells_foss: defined name %q refers to sheet index %d, workbook has %d sheet(s)",
			dn.Name, dn.LocalSheet-1, len(wb.Worksheets))
	}
	dn.raw = ""
	wb.DefinedNames = append(wb.DefinedNames, dn)
	wb.Modified = true
	return nil
}

// GetDefinedName returns the defined name with the given name (compared
// case-insensitively, as Excel does), or nil when absent.
func (wb *Workbook) GetDefinedName(name string) *DefinedName {
	if wb == nil {
		return nil
	}
	for _, dn := range wb.DefinedNames {
		if dn != nil && strings.EqualFold(dn.Name, name) {
			return dn
		}
	}
	return nil
}

// RemoveDefinedName deletes the named entry (case-insensitive match) and
// marks the workbook modified. An error is returned when no such name
// exists.
func (wb *Workbook) RemoveDefinedName(name string) error {
	if wb == nil {
		return fmt.Errorf("cells_foss: workbook is nil")
	}
	for i, dn := range wb.DefinedNames {
		if dn != nil && strings.EqualFold(dn.Name, name) {
			wb.DefinedNames = append(wb.DefinedNames[:i], wb.DefinedNames[i+1:]...)
			wb.Modified = true
			return nil
		}
	}
	return fmt.Errorf("cells_foss: no defined name %q", name)
}

// validateDefinedName enforces Excel's naming rules for defined names.
func validateDefinedName(name string) error {
	if name == "" {
		return fmt.Errorf("cells_foss: defined name is empty")
	}
	if utf8.RuneCountInString(name) > 255 {
		return fmt.Errorf("cells_foss: defined name %q is longer than 255 characters", name)
	}
	if r, _ := utf8.DecodeRuneInString(name); unicode.IsDigit(r) {
		return fmt.Errorf("cells_foss: defined name %q must not start with a digit", name)
	}
	if strings.HasPrefix(strings.ToLower(name), "_xlnm.") {
		return fmt.Errorf("cells_foss: defined name %q uses the reserved _xlnm. prefix", name)
	}
	for _, r := range name {
		switch {
		case unicode.IsLetter(r), unicode.IsDigit(r):
		case r == '_', r == '.', r == '?', r == '\\', r == '$':
		default:
			return fmt.Errorf("cells_foss: defined name %q contains an invalid character %q", name, r)
		}
	}
	// Names must not look like A1 or R1C1 cell references.
	if col, row, ok := parseA1CellRef(name); ok &&
		row <= maxRowCount && colToNum(col) < maxColCount {
		return fmt.Errorf("cells_foss: defined name %q looks like a cell reference", name)
	}
	if isR1C1Ref(name) {
		return fmt.Errorf("cells_foss: defined name %q looks like an R1C1 reference", name)
	}
	return nil
}

// isR1C1Ref reports whether name has the R<digits>C<digits> shape Excel
// forbids for defined names.
func isR1C1Ref(name string) bool {
	s := []rune(strings.ToUpper(name))
	i := 0
	if i >= len(s) || s[i] != 'R' {
		return false
	}
	i++
	digits := 0
	for i < len(s) && s[i] >= '0' && s[i] <= '9' {
		i++
		digits++
	}
	if digits == 0 || i >= len(s) || s[i] != 'C' {
		return false
	}
	i++
	digits = 0
	for i < len(s) && s[i] >= '0' && s[i] <= '9' {
		i++
		digits++
	}
	return digits > 0 && i == len(s)
}
