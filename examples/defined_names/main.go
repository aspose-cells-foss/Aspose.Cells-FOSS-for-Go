// Defined names example: create workbook-wide and sheet-scoped named
// ranges, then round-trip them through save/load.
//
//	cd examples && go run ./defined_names/
package main

import (
	"fmt"
	"os"

	"github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

func must(err error) {
	if err != nil {
		fmt.Fprintln(os.Stderr, "Error:", err)
		os.Exit(1)
	}
}

func main() {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]
	ws.Cells().Set("A1", 10)
	ws.Cells().Set("A2", 20)
	ws.Cells().Set("A3", 30)

	// A workbook-wide constant and a named range.
	must(wb.AddDefinedName(&cells_foss.DefinedName{
		Name:     "TaxRate",
		RefersTo: "0.19",
		Comment:  "VAT rate",
	}))
	must(wb.AddDefinedName(&cells_foss.DefinedName{
		Name:     "Scores",
		RefersTo: "Sheet1!$A$1:$A$3",
	}))
	// Sheet-scoped names carry LocalSheet (1-based); 0 means workbook-wide.
	_, err := wb.AddWorksheet("Data")
	must(err)
	must(wb.AddDefinedName(&cells_foss.DefinedName{
		Name:       "SheetLocal",
		RefersTo:   "Data!$A$1",
		LocalSheet: 2,
	}))

	// Excel's naming rules are enforced.
	if err := wb.AddDefinedName(&cells_foss.DefinedName{Name: "A1", RefersTo: "0"}); err != nil {
		fmt.Println("Cell-reference name rejected:", err)
	}

	path := "outputfiles/defined_names.xlsx"
	must(wb.Save(path))
	fmt.Printf("Saved %s\n", path)

	// Names round-trip through save/load, and can be edited or removed.
	loaded, err := cells_foss.LoadWorkbook(path)
	must(err)
	for _, dn := range loaded.DefinedNames {
		scope := "workbook"
		if dn.LocalSheet > 0 {
			scope = fmt.Sprintf("sheet %d", dn.LocalSheet)
		}
		fmt.Printf("  %-12s = %-18s (%s)\n", dn.Name, dn.RefersTo, scope)
	}
	loaded.GetDefinedName("TaxRate").SetRefersTo("0.21", loaded)
	must(loaded.RemoveDefinedName("SheetLocal"))
	must(loaded.Save(path))

	reloaded, err := cells_foss.LoadWorkbook(path)
	must(err)
	fmt.Println("After edit: TaxRate =", reloaded.GetDefinedName("TaxRate").RefersTo,
		"; SheetLocal removed:", reloaded.GetDefinedName("SheetLocal") == nil)
}
