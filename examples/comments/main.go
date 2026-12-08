// Comments example: attach, inspect, edit, and remove cell notes.
//
//	cd examples && go run ./comments/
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

	ws.Cells().Set("A1", "Revenue")
	ws.Cells().Set("B1", 1200)
	ws.Cells().Set("A2", "Cost")
	ws.Cells().Set("B2", 800)

	// Attach notes. Excel allows one comment per cell.
	_, err := ws.AddComment("B1", "Alice", "Provisional — pending audit")
	must(err)
	_, err = ws.AddComment("B2", "Bob", "Includes shipping")
	must(err)

	if _, err := ws.AddComment("B1", "Carol", "duplicate"); err != nil {
		fmt.Println("Duplicate comment rejected:", err)
	}

	path := "outputfiles/comments.xlsx"
	must(wb.Save(path))
	fmt.Printf("Saved %s\n", path)

	// Notes round-trip through save/load.
	loaded, err := cells_foss.LoadWorkbook(path)
	must(err)
	lws := loaded.Worksheets[0]
	for _, c := range lws.Comments {
		fmt.Printf("  %s [%s]: %s\n", c.Ref, c.Author, c.Text)
	}

	// Edit one note, remove another, and save again.
	lws.GetComment("B1").SetText("Audited — final figure")
	must(lws.RemoveComment("B2"))
	must(loaded.Save(path))
	fmt.Println("After edit: B1 updated, B2 removed")

	fmt.Println("Open in Excel — hover B1 to see the note.")
}
