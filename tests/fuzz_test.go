package cells_foss_test

import (
	"bytes"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// seedWorkbook builds a small valid .xlsx package in memory for fuzz seeds.
func seedWorkbook(tb testing.TB) []byte {
	tb.Helper()
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", "text")
	ws.Cells().Set("B1", 42.5)
	ws.Cells().Set("C1", true)
	ws.Cells().Set("A2", nil)
	c, _ := ws.Cells().Get("B2")
	if c == nil {
		ws.Cells().Set("B2", 1)
		c, _ = ws.Cells().Get("B2")
	}
	c.SetFormula("SUM(B1:B1)")
	var buf bytes.Buffer
	if err := wb.SaveTo(&buf); err != nil {
		tb.Fatalf("seed save: %v", err)
	}
	return buf.Bytes()
}

// FuzzLoadFrom feeds arbitrary bytes to the workbook loader. The loader must
// either return an error or produce a workbook that saves and reloads
// cleanly — it must never panic, hang, or write a corrupt package.
func FuzzLoadFrom(f *testing.F) {
	f.Add(seedWorkbook(f))
	f.Add([]byte("PK\x03\x04"))
	f.Add([]byte("not a zip at all"))
	f.Add([]byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1})
	f.Add([]byte("ECRX"))
	f.Fuzz(func(t *testing.T, data []byte) {
		wb, err := cells_foss.LoadFrom(bytes.NewReader(data))
		if err != nil || wb == nil {
			return
		}
		var out bytes.Buffer
		if err := wb.SaveTo(&out); err != nil {
			return
		}
		if _, err := cells_foss.LoadFrom(bytes.NewReader(out.Bytes())); err != nil {
			t.Fatalf("re-saved package does not load: %v", err)
		}
	})
}

// FuzzLoadFromWithPassword covers the decryption path (OLE/CFB and legacy
// ECRX containers) with hostile inputs: truncated headers, bogus
// EncryptionInfo streams, and mutated ciphertexts must yield errors, never
// panics.
func FuzzLoadFromWithPassword(f *testing.F) {
	wb := cells_foss.NewWorkbook()
	wb.Worksheets[0].Cells().Set("A1", "secret")
	if err := wb.SetPassword("hunter2"); err != nil {
		f.Fatalf("SetPassword: %v", err)
	}
	var buf bytes.Buffer
	if err := wb.SaveTo(&buf); err != nil {
		f.Fatalf("seed save: %v", err)
	}
	encrypted := buf.Bytes()
	f.Add(encrypted)
	f.Add(seedWorkbook(f))
	// Truncated CFB header.
	if len(encrypted) > 512 {
		f.Add(encrypted[:512])
	}
	f.Add([]byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0, 0, 0})
	f.Fuzz(func(t *testing.T, data []byte) {
		// Wrong password: must error, never panic or hang.
		if _, err := cells_foss.LoadFromWithPassword(bytes.NewReader(data), "wrong"); err == nil {
			// A plaintext package may legitimately load; that is fine.
			return
		}
		if wb, err := cells_foss.LoadFromWithPassword(bytes.NewReader(data), "hunter2"); err == nil && wb != nil {
			var out bytes.Buffer
			if err := wb.SaveTo(&out); err != nil {
				return
			}
		}
	})
}

// FuzzCalculateFormula feeds arbitrary formula text to the evaluator. It
// must return a value or an error for every input — no panics, no
// unbounded work (the engine caps length and nesting).
func FuzzCalculateFormula(f *testing.F) {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 10.0)
	ws.Cells().Set("A2", "text")
	ws.Cells().Set("A3", true)

	for _, seed := range []string{
		"SUM(A1:A3)", "1/0", "A1", "Sheet1!A1", "IF(A1>1,1,2)",
		"VLOOKUP(10,A1:A3,1,FALSE)", "((((", "SUM(", `"unterminated`,
		"#DIV/0!+1", "ROUND(1.005,2)", "COUNTIF(A1:A3,\">1\")",
	} {
		f.Add(seed)
	}
	f.Fuzz(func(t *testing.T, formula string) {
		_, _ = cells_foss.CalculateFormula(formula, ws)
	})
}
