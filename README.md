# Aspose.Cells FOSS for Go

[![Go Version](https://img.shields.io/badge/Go-%3E%3D1.24.5-blue)](https://go.dev) [![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE) [![Go Reference](https://pkg.go.dev/badge/github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26.svg)](https://pkg.go.dev/github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26) [![Contributors](https://img.shields.io/github/contributors/aspose-cells-foss/Aspose.Cells-FOSS-for-Go.svg)](https://github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/graphs/contributors)

[![Aspose.Cells FOSS for Go](https://products.aspose.org/media/cells/go/banner-readme.png)](https://products.aspose.org/cells/go/)

Aspose.Cells FOSS for Go is a pure-Go library for creating, reading, and writing Excel workbooks —
ECMA-376 Office Open XML `.xlsx` and `.xlsm` spreadsheets — with no third-party dependency. It
covers cell data and A1-style addressing, styles and number formats, worksheet layout (merged
cells, freeze panes, hyperlinks, row insert/delete), a built-in formula engine with cross-sheet
references and Excel error values, data validation, conditional formatting, structured tables,
charts, pivot tables, embedded pictures, VBA project round-tripping, CSV import and export,
low-memory row streaming for large files, stream I/O over any `io.Reader`/`io.Writer`, and
Excel-compatible password encryption.

## Navigation

- [At a Glance](#at-a-glance)
- [Key Capabilities](#key-capabilities)
- [Installation](#installation)
- [Dependencies](#dependencies)
- [Quick Start](#quick-start)
- [Additional Examples](#additional-examples)
- [Project Structure](#project-structure)
- [API Reference](#api-reference)
- [Documentation & Resources](#documentation--resources)
- [Scope and Limitations](#scope-and-limitations)
- [Development and Testing](#development-and-testing)
- [License](#license)

## At a Glance

```mermaid
%%{init: {"flowchart": {"useMaxWidth": true}}}%%
flowchart TD
  subgraph StartingPoints["Starting Points"]
    direction LR
    i1["An existing XLSX workbook (including password-protected)"]
    i2["CSV files"]
  end
  PRODUCT["Aspose.Cells FOSS for Go"]
  subgraph Capabilities["Core Capabilities"]
    direction LR
    subgraph capl[" "]
      direction TB
      c1["Cell read and write (A1-style references)"]
      c2["Styles, number formats, and Excel date serials"]
      c3["Formula engine: 53 functions, structured refs, CalculateAll recalc"]
      c4["Layout: merges, freeze panes, hyperlinks, row insert/delete"]
      c5["Data validation, tables, charts, and pivot tables"]
    end
    subgraph capr[" "]
      direction TB
      c6["Conditional formatting (DXF styles, scales, bars, icons)"]
      c7["Picture embedding and VBA project round-trip"]
      c8["CSV import/export and streaming row reader"]
      c9["Stream I/O (io.Reader / io.Writer)"]
      c10["Excel-compatible Agile Encryption"]
    end
  end
  subgraph Outputs["Outputs"]
    direction TB
    o1["XLSX workbooks (including password-protected)"]
    o2["CSV files"]
  end
  StartingPoints --> PRODUCT --> Capabilities --> Outputs
```

## Key Capabilities

- Cell values are read and written through `Cells.Get`/`Cells.Set`, addressed by A1-style
  references (`"A1"`, `"B2"`) and covering `string`, `float64`, `int`, and `bool` values, with
  type-safe `Cell.AsString`/`AsFloat64`/`AsInt` accessors for reading.
- Font, fill, alignment, and borders combine into a `Style` applied to any cell via
  `Cell.SetStyle`, with automatic deduplication of identical styles when it is called. Styles carry
  number formats (built-in or custom codes), and `TimeToSerial`/`SerialToTime` convert between
  Go times and Excel date serials (1900 date system).
- Worksheets support merged cells, column widths, row heights, hidden rows and columns, outline
  grouping, freeze panes, auto-filters, cell hyperlinks, cell comments (notes), page setup,
  margins, and print options, and sheet protection, plus `InsertRow`/`DeleteRow` that shift cells
  and every range-bearing feature (merges, validations, tables, chart ranges, anchors — formula
  text is not rewritten). Workbooks carry defined names (`AddDefinedName`) with Excel's naming
  rules enforced.
- Formulas are stored with `Cell.SetFormula` and evaluated by the built-in `CalculateFormula`
  engine: 53 functions (aggregation, criteria ranges such as `SUMIFS`/`COUNTIFS`, lookup, logic
  including `IFERROR`, math, text including `TEXT`, and date/time), arithmetic (`+ - * / ^ &`)
  and comparison operators, cross-sheet references (`Sheet2!A1`, `'My Sheet'!B2:C3`), table
  structured references (`Sales[Amount]`), and Excel error values (`#DIV/0!` and friends) that
  propagate through evaluation. `Workbook.CalculateAll` refreshes every formula cell's cached
  value in dependency order, with cycle detection.
- Data validation rules (`DataValidation`) restrict a range to dropdown lists, whole numbers,
  decimals, dates, times, text length, or a custom formula; the value-comparing types (whole,
  decimal, date, time, text length) take any of the eight comparison operators. Rules carry custom
  error messages, error styles, and input prompts; conditional formatting (`ConditionalFormatting`) covers cellIs/text/
  expression rules with DXF styles plus color scales, data bars, icon sets, and top-N rules;
  structured `Table` ranges add header rows and auto-filters; `Chart` objects (bar, line, pie,
  scatter, area, doughnut, radar) carry axis titles, legends, data labels, and bar
  direction/grouping; `PivotTable` objects summarize a source range (on the same or another
  sheet) with row, column, and data fields; `Picture` objects (PNG or JPEG) embed images; and VBA
  projects (`vbaProject.bin`) round-trip for `.xlsm` workbooks.
- `Workbook.SaveTo` writes to any `io.Writer`, and `LoadFrom`/`LoadFromWithPassword` read from
  any `io.Reader` — HTTP responses, zip entries, and network streams work without touching disk.
- `Workbook.ExportToCSV` and `Workbook.ImportFromCSV` move data to and from CSV with a
  caller-supplied delimiter; export converts typed cell values to their CSV string form via
  `CellToString` and writes a UTF-8 BOM with CRLF line endings for Excel; import converts a field
  to a number only when its canonical text matches exactly, so `007`, `1.50`, and `1e5` stay text.
- The streaming reader (`StreamingReader.ProcessRows`) handles very large files with row-by-row
  processing, reading directly from the source path without first building the shared
  `Workbook`/`Worksheet` model, the sheet XML is streamed, but the shared-strings table is loaded
  in full, so memory grows with the number of distinct strings rather than staying bounded by one row.
- `Workbook.SetPassword` adds ECMA-376 Agile Encryption (SHA-512 key derivation, AES-256-CBC,
  HMAC-SHA512 integrity) in a standard OLE/CFB container that Microsoft Excel opens directly;
  `Workbook.CheckPassword` verifies a password in constant time.

## Installation

```bash
go get github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss
```

The module supports Go 1.24.5 or later and has zero third-party dependencies — encryption and
everything else builds on the Go standard library alone. The package name (`cells_foss`) matches the last element of its import path, so no alias is needed:

```go
package main

import (
	"fmt"

	"github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

func main() {
	wb := cells_foss.NewWorkbook()
	fmt.Println(len(wb.Worksheets))
}
```

## Dependencies

### Required Package Dependencies

No required third-party package dependencies.

### Native and System Requirements

- Go 1.24.5 or later (`go.mod`'s `go 1.24.5` directive).

## Quick Start

Create a workbook, write a couple of cells, and save it to disk:

```go
package main

import "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"

func main() {
	// Create.
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	// Write.
	ws.Cells().Set("A1", "Hello, World!")
	ws.Cells().Set("B1", 42)

	// Save.
	wb.Save("hello.xlsx")
}
```

Run `go run main.go` to produce `hello.xlsx`.

Load an existing workbook, read and update a cell, then save the result. This is a fragment, not a complete program: add `package main`, wrap it in `func main()`, add the `fmt` and `cells_foss` imports, and create `input.xlsx` in the working directory first.

```go
wb, _ := cells_foss.LoadWorkbook("input.xlsx")
ws := wb.Worksheets[0]

cell, _ := ws.Cells().Get("A1")
fmt.Println("Current value:", cell.AsString())

ws.Cells().Set("A1", "Updated value")
wb.Save("output.xlsx")
```

## Additional Examples

Runnable programs for most capabilities live under `examples/` in the repository. No example
covers page setup (`SetPageSetup`, `SetPageMargins`, `SetPrintOptions`), sheet protection
(`SetSheetProtection`), renaming a worksheet (`RenameWorksheet`), or the filtered and ranged
streaming readers (`ProcessRowsWithFilter`, `ProcessRowsWithRange`, `ProcessRowsWithColumns`). The formula
engine example is shown directly below; the rest are collapsed for space.

### Formulas and the Calculation Engine

This is a fragment, not a complete program: add `package main` and the `fmt` and `cells_foss` imports as in the Quick Start. It writes to `outputfiles/`, so create that directory first with `mkdir outputfiles`; the library does not create it and the Save error is not checked.

```go
func main() {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	// ---- Populate sales data ----
	data := []float64{1200, 850, 1400, 960, 1780}
	headers := []string{"Month", "Sales"}

	ws.Cells().Set("A1", headers[0])
	ws.Cells().Set("B1", headers[1])

	months := []string{"Jan", "Feb", "Mar", "Apr", "May"}
	for i, m := range months {
		row := i + 2
		ws.Cells().Set(fmt.Sprintf("A%d", row), m)
		ws.Cells().Set(fmt.Sprintf("B%d", row), data[i])
	}

	// ---- Add formula cells ----
	lastDataRow := len(data) + 1
	totalRef := fmt.Sprintf("B2:B%d", lastDataRow)

	// SUM formula.
	ws.Cells().Set("B7", nil)
	sumCell, _ := ws.Cells().Get("B7")
	sumCell.SetFormula(fmt.Sprintf("SUM(%s)", totalRef))

	// AVERAGE formula.
	ws.Cells().Set("B8", nil)
	avgCell, _ := ws.Cells().Get("B8")
	avgCell.SetFormula(fmt.Sprintf("AVERAGE(%s)", totalRef))

	// Labels.
	ws.Cells().Set("A7", "TOTAL")
	ws.Cells().Set("A8", "AVERAGE")

	// ---- Evaluate formulas with the engine ----
	for _, row := range []int{7, 8} {
		cell, _ := ws.Cells().Get(fmt.Sprintf("B%d", row))
		formula := cell.GetFormula()
		result, err := cells_foss.CalculateFormula(formula, ws)
		if err != nil {
			fmt.Printf("  %s = ERROR: %v\n", formula, err)
		} else {
			fmt.Printf("  %s = %v\n", formula, result)
		}
	}

	wb.Save("outputfiles/formula.xlsx")
}
```

<details>
<summary>View Additional Examples</summary>

### Data Validation

This is a fragment, not a complete program: add `package main` and the `fmt` and `cells_foss` imports as in the Quick Start. It writes to `outputfiles/`, so create that directory first with `mkdir outputfiles`; the library does not create it and the Save error is not checked.

```go
func main() {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	ws.Cells().Set("A1", "Fruit")
	ws.Cells().Set("A2", "Apple")
	ws.Cells().Set("A3", "Banana")

	// Create a list-type data validation.
	dv := &cells_foss.DataValidation{
		Type:             cells_foss.DataValidationTypeList,
		Formula1:         `"Apple,Banana,Cherry,Dragonfruit"`,
		AllowBlank:       true,
		ShowErrorMessage: true,
		ErrorTitle:       "Invalid Fruit",
		ErrorMessage:     "Please pick a fruit from the list.",
		ErrorStyle:       cells_foss.ErrorStyleStop,
	}

	if err := ws.AddDataValidation("A2:A10", dv); err != nil {
		fmt.Printf("Error: %v\n", err)
		return
	}

	wb.Save("outputfiles/data_validation.xlsx")
}
```

### Picture Embedding

This is a complete program. It writes to `outputfiles/`, so create that directory first with `mkdir outputfiles`; the library does not create it and the Save error is not checked.

```go
package main

import (
	"bytes"
	"fmt"
	"image"
	"image/color"
	"image/png"

	"github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

// generateSmallPNG encodes a 1x1 white PNG image with the standard library.
func generateSmallPNG() []byte {
	img := image.NewRGBA(image.Rect(0, 0, 1, 1))
	img.Set(0, 0, color.White)
	var buf bytes.Buffer
	if err := png.Encode(&buf, img); err != nil {
		panic(err)
	}
	return buf.Bytes()
}

func main() {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	ws.Cells().Set("A1", "Product Catalog")

	pic := cells_foss.NewPicture(generateSmallPNG(), "png")
	pic.Width = 100
	pic.Height = 80
	pic.SetAnchor(4, 1) // Excel row 5, column B (0-based row 4, column 1)

	if err := ws.AddPicture(pic); err != nil {
		fmt.Printf("Error adding picture: %v\n", err)
		return
	}

	wb.Save("outputfiles/picture.xlsx")
}
```

### Streaming Large Files

This is a fragment, not a complete program: it needs `outputfiles/streaming_data.xlsx` to exist first, and `package main`, the `fmt` and `os` imports, and the `cells_foss` import added as in the Quick Start.

```go
func main() {
	sr := cells_foss.NewStreamingReader("outputfiles/streaming_data.xlsx")
	rowCount := 0
	var totalScore float64

	err := sr.ProcessRows("Sheet1", func(rowIdx int, cells map[string]string) error {
		rowCount++
		if score, ok := cells["C"+fmt.Sprint(rowIdx)]; ok {
			var s float64
			fmt.Sscanf(score, "%f", &s)
			totalScore += s
		}
		return nil
	})
	if err != nil {
		fmt.Fprintf(os.Stderr, "Error streaming: %v\n", err)
		os.Exit(1)
	}
	fmt.Printf("Streamed %d rows, total score %.0f\n", rowCount, totalScore)
}
```

### Styling

This is a fragment, not a complete program: add `package main` and the `cells_foss` import as in the Quick Start. It writes to `outputfiles/`, so create that directory first with `mkdir outputfiles`; the library does not create it and the Save error is not checked.

```go
func main() {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	boldStyle := cells_foss.NewStyle()
	boldStyle.Font.Bold = true
	boldStyle.Font.Size = 12

	headers := []string{"Item", "Category", "Price", "In Stock"}
	for i, h := range headers {
		ref := string(rune('A'+i)) + "1"
		ws.Cells().Set(ref, h)
		cell, _ := ws.Cells().Get(ref)
		cell.SetStyle(boldStyle)
	}

	wb.Save("outputfiles/style.xlsx")
}
```

### Structured Tables

This is a fragment, not a complete program: add `package main` and the `cells_foss` import as in the Quick Start. It writes to `outputfiles/`, so create that directory first with `mkdir outputfiles`; the library does not create it and the Save error is not checked.

```go
func main() {
	wb := cells_foss.NewWorkbook()
	ws := wb.Worksheets[0]

	headers := []string{"Product", "Q1", "Q2", "Q3", "Q4", "Total"}
	for i, h := range headers {
		ref := string(rune('A'+i)) + "1"
		ws.Cells().Set(ref, h)
	}

	// ... populate data rows (see examples/table/main.go) ...

	tbl := ws.AddTable("A1:F6")
	tbl.HasHeaderRow = true
	tbl.StyleName = "TableStyleMedium6"

	wb.Save("outputfiles/table.xlsx")
}
```

### CSV Import

This is a fragment, not a complete program: it needs `outputfiles/employees.csv` to exist first, and `package main`, the `fmt` and `os` imports, and the `cells_foss` import added as in the Quick Start.

```go
func main() {
	csvPath := "outputfiles/employees.csv"

	wb := cells_foss.NewWorkbook()
	if err := wb.ImportFromCSV(csvPath, "Employees", ','); err != nil {
		fmt.Fprintf(os.Stderr, "Error importing CSV: %v\n", err)
		os.Exit(1)
	}

	ws := wb.Worksheets[1] // second sheet; index 0 is the default "Sheet1"
	fmt.Printf("Imported sheet: %q\n", ws.Name)

	wb.Save("outputfiles/csv_imported.xlsx")
}
```

</details>

## Project Structure

The library source lives under `aspose/cells_foss/`, with runnable examples, tests, a
verification tool, and a usage guide alongside it at the repository root:

```
├── aspose/cells_foss/        # Library source code
│   ├── workbook.go           #   Workbook entry point, save/load dispatch, stream I/O
│   ├── worksheet.go          #   Worksheet model, AddWorksheet (Excel name rules)
│   ├── cell.go / cells.go    #   Cell model and A1-keyed collection
│   ├── style.go              #   Font, fill, border, alignment, number format
│   ├── number_format.go      #   Number format codes and Excel date serials (1900 system)
│   ├── layout.go             #   Merges, column widths, row heights, freeze panes, auto-filter
│   ├── pagesetup.go          #   Page setup and print options
│   ├── comments.go           #   Cell comments (notes)
│   ├── defined_names.go      #   Workbook defined names (AddDefinedName naming rules)
│   ├── rowops.go             #   InsertRow/DeleteRow with full feature shifting
│   ├── hyperlink.go          #   Cell hyperlinks (external and internal)
│   ├── formula_engine.go     #   Formula evaluation (functions, arithmetic, cross-sheet refs)
│   ├── functions_ext.go      #   Extended built-in formula functions (31 of the 53)
│   ├── recalc.go             #   CalculateAll and CalculateSheet with dependency ordering and cycle handling
│   ├── error_value.go        #   Excel error values with propagation through formulas
│   ├── datavalidation.go     #   Data validation (types and comparison operators)
│   ├── conditional_format.go #   Conditional formatting (DXF, scales, bars, icons, top-N)
│   ├── table.go              #   Structured tables
│   ├── structured_refs.go    #   Table structured references (minimum viable subset)
│   ├── chart.go              #   Charts: bar, line, pie, scatter, area, doughnut, radar; axes, legend, data labels
│   ├── pivot_table.go        #   Pivot tables
│   ├── picture.go            #   Picture embedding
│   ├── macro.go              #   VBA project storage (.xlsm round-trip)
│   ├── csv_handler.go        #   CSV import/export
│   ├── test_helpers.go       #   Shared test fixtures: MinimalPNG, WriteTestXLSX, ReadTestZipEntry
│   ├── streaming_reader.go   #   Streaming row reader for large files
│   ├── crypto.go             #   Agile Encryption (SHA-512 + AES-256-CBC)
│   ├── olecfb.go             #   OLE/CFB container for encrypted workbooks
│   ├── errors.go             #   Custom error types
│   ├── xmlloader.go / xmlsaver.go                    # Workbook and sheet XML load/save
│   ├── xml_feature_loader.go / xml_feature_saver.go  # Styles, tables, drawings, CF, charts
│   └── xml_sharedstrings_loader.go                   # sharedStrings.xml loading
├── tests/                    # Integration tests (public API)
├── examples/                 # Runnable example programs
│   ├── add_worksheet/            #   Adding named worksheets
│   ├── basic/                    #   Create and save
│   ├── chart/                    #   Charts with axes and legend
│   ├── comments/                 #   Cell comments (notes)
│   ├── conditional_format/       #   Conditional formatting rules
│   ├── csv_export/               #   CSV export
│   ├── csv_import/               #   CSV import
│   ├── data_validation/          #   Data validation
│   ├── defined_names/            #   Workbook and sheet-scoped defined names
│   ├── encryption/               #   Password-protected workbooks
│   ├── formula/                  #   Formulas and calculation
│   ├── layout/                   #   Merges, widths, freeze panes, auto-filter
│   ├── load_modify_save/         #   Load, modify, save
│   ├── macro/                    #   VBA project round-trip (.xlsm)
│   ├── number_format/            #   Number formats and date serials
│   ├── picture/                  #   Picture embedding
│   ├── pivot_table/              #   Pivot tables
│   ├── row_operations/           #   Row insertion and deletion
│   ├── stream_io/                #   Save to and load from in-memory streams
│   ├── streaming/                #   Streaming large data
│   ├── style/                    #   Style application
│   ├── table/                    #   Structured tables
│   ├── typed_access/             #   Typed cell accessors
│   └── go.mod                #   Separate module for examples (see Development and Testing)
├── docs/                     # Documentation
│   └── usage.md              #   Detailed usage guide
├── verify/                   # Verification tool
│   └── check_open_xlsx.go    #   .xlsx structure validator
├── doc.go                    # Package-level documentation
├── AGENTS.md                 # AI-assisted development guide
├── go.mod
├── go.sum
└── README.md
```

## API Reference

The library's public surface is centered on `Workbook` and `Worksheet` — created with
`NewWorkbook`/`LoadWorkbook` and exposing a `*Cells` collection through `Worksheet.Cells()` — with
supporting types (`Style`, `DataValidation`, `Table`, `Picture`, `StreamingReader`) for styling,
validation, structured ranges, images, and low-memory row access. Charts, pivot tables,
conditional formatting, VBA project round-tripping, and password encryption are also part of the
public API (see [Key Capabilities](#key-capabilities)); their reference pages are pending a
documentation-site regeneration and are not yet listed in the table below.

<details>
<summary>View the Supported Public API Surface</summary>

### Aspose

| Class | Description |
|---|---|
| `Alignment` | Alignment controls how cell content is positioned within the cell bounds. |
| `Border` | Border defines which sides of a cell have a visible rule and the colour of those rules. |
| `Cell` | Cell represents a single cell in a worksheet grid. |
| `Cells` | Cells is a collection of Cell values indexed by A1-style string references (e.g. "A1", "B2", "Z100"). |
| `DataValidation` | DataValidation represents a single data-validation rule applied to a range of cells on a worksheet. |
| `Fill` | Fill describes the background appearance of a cell. |
| `Font` | Font describes the typographic properties applied to cell text. |
| `Picture` | Picture represents an image embedded in a worksheet. |
| `RowCallback` | RowCallback is invoked by StreamingReader.ProcessRows once for every row in the worksheet. |
| `StreamingReader` | StreamingReader reads an .xlsx workbook row by row without loading the entire sheet XML into memory. |
| `Style` | Style groups font, fill, alignment, and border settings into a formatting record. |
| `Table` | Table represents a structured range of data (a "table" in Excel terminology) with optional header row and built-in auto-filter. |
| `Workbook` | Workbook is the top-level object representing an Excel workbook. |
| `Worksheet` | Worksheet represents a single sheet within a workbook. |

</details>

## Documentation & Resources

- **[Getting started guide](https://docs.aspose.org/cells/go/)** — Go documentation for
  Aspose.Cells FOSS: loading, editing, styling, and saving spreadsheets.
- **[How-to guides & FAQ](https://kb.aspose.org/cells/go/)** — Go knowledge base for Aspose.Cells
  FOSS: how-to articles, FAQ, and troubleshooting guides.
- **[Full API reference](https://reference.aspose.org/cells/go/)** — the complete, browsable
  reference for the currently-documented public types (the [API reference](#api-reference)
  section above covers the essentials).
- **[CHANGELOG.md](CHANGELOG.md)** — release history; the current release is **26.12**.
- **[AGENTS.md](AGENTS.md)** — the repository's own contribution guide for AI-assisted
  development, covering source-of-truth conventions and areas to avoid changing without review.
- Found a bug or have a feature request?
  [Open an issue](https://github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/issues) on GitHub.

## Scope and Limitations

- Cell references are A1-style strings only (`"A1"`, `"B2"`); tuple/array indices (e.g. `[0, 0]`)
  are not supported.
- `CalculateFormula` covers the engine's 53 built-in functions (22 in the core switch and 31 in the extended set), arithmetic and
  comparison operators, and same-workbook cross-sheet references; the full Excel function library
  and external-workbook references (`[Book.xlsx]Sheet!A1`) are not included. Formula values are
  recalculated only through `Workbook.CalculateAll` or `Worksheet.CalculateSheet`. `InsertRow`/`DeleteRow` shift cell positions and range
  features, but formula text is not rewritten.
- Number formats use the 1900 date system only: `TimeToSerial`/`SerialToTime` reject serials
  below 61 (ambiguous because of Excel's 1900 leap-year bug) and dates beyond 9999-12-31. The
  1904 date system is not supported.
- Charts cover bar, line, pie, scatter, area, doughnut, and radar with axis titles, hidden axes, legends, and data labels;
  3D and combo charts, secondary axes, and gridline styling are not supported, and
  chart data is referenced by cell range, not embedded. Pivot tables cover row, column, and
  data fields; calculated fields, grouping, and custom aggregations are not supported.
- Conditional formatting does not cover the Excel 2010+ extensions (x14 gradient data bars,
  negative-value formats).
- Parts the library does not model are preserved byte-for-byte on round-trip when the
  workbook is unmodified; a modified save keeps `docProps/`, `xl/theme/`, `customXml/`, and the VBA project
  (`xl/vbaProject.bin`) when present.
- VBA support is storage-only: `vbaProject.bin` bytes round-trip, but VBA code cannot be
  created, edited, or executed.
- CSV import (`ImportFromCSV`) converts a field to a number only when its canonical text matches
  exactly, so `007`, `1.50`, and `1e5` stay text; export (`ExportToCSV`) converts typed cell
  values to their CSV string form via `CellToString`.
- On save, unmodified content is reused verbatim from the original XML byte-for-byte, and only
  content touched since load is regenerated — round-trip fidelity depends on this split, not a
  full re-serialization of every part.
- Generated XML follows ECMA-376's own element ordering; this preserves round-trip compatibility
  but isn't independently configurable.

These limitations don't apply to
[Aspose.Cells for Go Enterprise Edition](https://products.aspose.com/cells/go-cpp/), which adds
the complete Excel formula function library, additional file-format coverage, and commercial
support.

## Development and Testing

Run the full test suite from the repository root:

```bash
go test ./...
```

<details>
<summary>More Test and Example Commands</summary>

Run only the integration tests (the public API surface):

```bash
go test ./tests/ -v
```

Run every bundled example program:

```bash
cd examples
for d in */; do go run ./$d; done
```

`examples/` is its own Go module, with a `replace` directive already pointing it back at the
repository root — the exact version named in its `require` line never needs to resolve to a real
published release, only to satisfy Go's own version-string syntax. If building or running anything
under `examples/` reports an invalid module version, replace that line's version with any
well-formed pseudo-version for major version 26 and re-run.

Most example programs write their output to relative `outputfiles/` paths in the working directory; `examples/stream_io` works entirely in memory. The library does not create that directory, so create it before running an example. The bundled loop above also reaches `outputfiles/` once it exists; that directory has no Go file, so `go run` reports "no Go files" for it and the remaining examples still run. Avoid committing generated `.xlsx`/`.csv` files or that directory's contents.

For a complete usage walkthrough beyond this README, see the repository's own
[docs/usage.md](docs/usage.md).

</details>

## License

This project is licensed under the [MIT License](LICENSE). The MIT License permits use, copying,
modification, distribution, sublicensing, and commercial use, provided its copyright and
permission notice are retained. The software is provided without warranty.
