package cells_foss

import "fmt"

// ChartType enumerates the supported chart types.
type ChartType string

// Supported chart types.
const (
	ChartTypeBar      ChartType = "bar"
	ChartTypeLine     ChartType = "line"
	ChartTypePie      ChartType = "pie"
	ChartTypeScatter  ChartType = "scatter"
	ChartTypeArea     ChartType = "area"
	ChartTypeDoughnut ChartType = "doughnut"
	ChartTypeRadar    ChartType = "radar"
)

// Chart represents a chart embedded in a worksheet.
type Chart struct {
	// Type is the chart type: "bar", "line", "pie", "scatter", or "area".
	Type ChartType

	// Title is the chart title displayed above the chart.
	Title string

	// Series holds the data series to plot. For scatter charts, each
	// series' Categories range supplies the numeric X values and Values
	// supplies the Y values.
	Series []*ChartSeries

	// Anchor specifies the position of the chart on the worksheet.
	Anchor ChartAnchor

	// Width is the chart width in pixels.
	Width int

	// Height is the chart height in pixels.
	Height int

	// Name is the internal name used in drawing XML.
	Name string

	// BarDir selects the direction of bar charts: "col" (vertical, the
	// default) or "bar" (horizontal). Ignored by other chart types.
	BarDir string

	// Grouping selects the bar chart grouping: "clustered" (the default),
	// "stacked", or "percentStacked". Ignored by other chart types.
	Grouping string

	// GapWidth is the gap between bar categories in percent of the bar
	// width; 0 writes Excel's default (150). Ignored by other chart types.
	GapWidth int

	// XAxis configures the category axis (scatter: the bottom value
	// axis). Nil uses Excel defaults. Ignored by pie charts.
	XAxis *ChartAxis

	// YAxis configures the value axis. Nil uses Excel defaults.
	// Ignored by pie charts.
	YAxis *ChartAxis

	// Legend adds a legend to the chart. Nil omits the legend element.
	Legend *ChartLegend

	// DataLabels turns on data labels for every series of the chart.
	// Nil omits the dLbls element (Excel's default: no labels).
	DataLabels *ChartDataLabels

	// HoleSize is the doughnut hole size in percent (10-90); 0 saves
	// Excel's default of 75. Ignored by other chart types.
	HoleSize int

	// RadarStyle is the radar rendering style: "" or "standard" (the
	// default), "marker", or "filled". Ignored by other chart types.
	RadarStyle string
}

// ChartDataLabels configures which parts of each data point are labeled
// when Chart.DataLabels is set.
type ChartDataLabels struct {
	ShowValue        bool
	ShowCategoryName bool
	ShowSeriesName   bool
	ShowLegendKey    bool
	ShowPercent      bool // meaningful on pie and doughnut charts
}

// ChartAxis configures one axis of a chart.
type ChartAxis struct {
	// Title is the axis title; empty omits the title element.
	Title string

	// Hidden writes <c:delete val="1"/>, suppressing the axis in Excel.
	Hidden bool
}

// LegendPosition enumerates where a chart legend is drawn (ST_LegendPos).
type LegendPosition string

// Supported legend positions.
const (
	LegendRight  LegendPosition = "r"
	LegendLeft   LegendPosition = "l"
	LegendTop    LegendPosition = "t"
	LegendBottom LegendPosition = "b"
)

// ChartLegend configures a chart's legend.
type ChartLegend struct {
	// Position is where the legend is drawn; empty means LegendRight.
	// Unknown values are saved as LegendRight.
	Position LegendPosition

	// Overlay draws the legend over the plot area instead of beside it.
	Overlay bool
}

// ChartSeries represents a single data series in a chart.
type ChartSeries struct {
	// Name is the series name displayed in the legend.
	Name string

	// Categories is the A1-style range for category labels (e.g., "A1:A10").
	Categories string

	// Values is the A1-style range for data values (e.g., "B1:B10").
	Values string
}

// ChartAnchor specifies the position of a chart on the worksheet.
type ChartAnchor struct {
	// Row is the 0-based row index of the anchor position.
	Row int

	// Col is the 0-based column index of the anchor position.
	Col int

	// RowOff is the vertical offset from the top of the anchor row, in EMUs.
	RowOff int64

	// ColOff is the horizontal offset from the left of the anchor column, in EMUs.
	ColOff int64
}

// AddChart adds a chart to the worksheet. The chart must have at least one
// series with valid data ranges.
//
//	chart := &cells_foss.Chart{
//	    Type:   cells_foss.ChartTypeBar,
//	    Title:  "Sales Data",
//	    Series: []*cells_foss.ChartSeries{
//	        {
//	            Name:       "Revenue",
//	            Categories: "A2:A10",
//	            Values:     "B2:B10",
//	        },
//	    },
//	    Anchor: cells_foss.ChartAnchor{Row: 0, Col: 2},
//	    Width:  400,
//	    Height: 300,
//	}
//	ws.AddChart(chart)
func (ws *Worksheet) AddChart(chart *Chart) error {
	if chart == nil {
		return fmt.Errorf("cells_foss: Chart is nil")
	}
	switch chart.Type {
	case ChartTypeBar, ChartTypeLine, ChartTypePie, ChartTypeScatter, ChartTypeArea,
		ChartTypeDoughnut, ChartTypeRadar:
	default:
		return fmt.Errorf("cells_foss: unsupported chart type %q", chart.Type)
	}
	if len(chart.Series) == 0 {
		return fmt.Errorf("cells_foss: Chart must have at least one series")
	}
	for i, ser := range chart.Series {
		if ser == nil || (ser.Values == "" && ser.Categories == "") {
			return fmt.Errorf("cells_foss: chart series %d has no data ranges", i)
		}
	}
	if chart.Width <= 0 || chart.Height <= 0 {
		return fmt.Errorf("cells_foss: Chart width and height must be positive")
	}

	// Auto-assign a unique name when the caller did not set one. The
	// counter skips names already in use so removals cannot produce
	// duplicates.
	if chart.Name == "" {
		used := make(map[string]bool, len(ws.Charts))
		for _, existing := range ws.Charts {
			used[existing.Name] = true
		}
		for n := len(ws.Charts) + 1; ; n++ {
			name := fmt.Sprintf("Chart %d", n)
			if !used[name] {
				chart.Name = name
				break
			}
		}
	}

	ws.Charts = append(ws.Charts, chart)
	ws.Modified = true
	if ws.cells != nil && ws.cells.wb != nil {
		ws.cells.wb.Modified = true
	}
	return nil
}

// RemoveChart removes the chart at the specified index.
func (ws *Worksheet) RemoveChart(index int) error {
	if index < 0 || index >= len(ws.Charts) {
		return fmt.Errorf("cells_foss: chart index %d out of range", index)
	}
	ws.Charts = append(ws.Charts[:index], ws.Charts[index+1:]...)
	ws.Modified = true
	if ws.cells != nil && ws.cells.wb != nil {
		ws.cells.wb.Modified = true
	}
	return nil
}
