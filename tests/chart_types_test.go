package cells_foss_test

import (
	"strings"
	"testing"

	cells_foss "github.com/aspose-cells-foss/Aspose.Cells-FOSS-for-Go/v26/aspose/cells_foss"
)

func TestChart_DoughnutRoundTrip(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	chart := &cells_foss.Chart{
		Type: cells_foss.ChartTypeDoughnut,
		Series: []*cells_foss.ChartSeries{
			{Name: "S1", Categories: "A2:A5", Values: "B2:B5"},
		},
		HoleSize:   50,
		DataLabels: &cells_foss.ChartDataLabels{ShowPercent: true, ShowValue: true},
		Width:      400,
		Height:     300,
	}
	path, xmlStr := saveChartWorkbook(t, wb, chart)

	assertContains(t, xmlStr, `<c:doughnutChart>`, "doughnutChart")
	assertContains(t, xmlStr, `<c:holeSize val="50"/>`, "holeSize")
	assertContains(t, xmlStr, `<c:showPercent val="1"/>`, "showPercent label")
	assertContains(t, xmlStr, `<c:showVal val="1"/>`, "showVal label")
	for _, banned := range []string{`<c:axId`, `<c:catAx>`, `<c:valAx>`} {
		if strings.Contains(xmlStr, banned) {
			t.Errorf("doughnut must not contain %s\n%s", banned, xmlStr)
		}
	}

	ch := loadFirstChart(t, path)
	if ch.Type != cells_foss.ChartTypeDoughnut {
		t.Errorf("Type = %q", ch.Type)
	}
	if ch.HoleSize != 50 {
		t.Errorf("HoleSize = %d, want 50", ch.HoleSize)
	}
	if ch.DataLabels == nil || !ch.DataLabels.ShowPercent || !ch.DataLabels.ShowValue || ch.DataLabels.ShowSeriesName {
		t.Errorf("DataLabels = %+v", ch.DataLabels)
	}
	if ch.XAxis != nil || ch.YAxis != nil {
		t.Error("doughnut axes should be nil")
	}
}

func TestChart_RadarRoundTrip(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	chart := &cells_foss.Chart{
		Type: cells_foss.ChartTypeRadar,
		Series: []*cells_foss.ChartSeries{
			{Name: "S1", Categories: "A2:A5", Values: "B2:B5"},
			{Name: "S2", Categories: "A2:A5", Values: "C2:C5"},
		},
		RadarStyle: "marker",
		XAxis:      &cells_foss.ChartAxis{Title: "Phase"},
		DataLabels: &cells_foss.ChartDataLabels{ShowValue: true},
		Width:      400,
		Height:     300,
	}
	path, xmlStr := saveChartWorkbook(t, wb, chart)

	assertContains(t, xmlStr, `<c:radarChart>`, "radarChart")
	assertContains(t, xmlStr, `<c:radarStyle val="marker"/>`, "radarStyle")
	assertContains(t, xmlStr, `<c:catAx>`, "category axis")
	assertContains(t, xmlStr, `<c:valAx>`, "value axis")
	// CT_RadarChart order: radarStyle before series before dLbls before axId.
	iStyle := strings.Index(xmlStr, "<c:radarStyle")
	iSer := strings.Index(xmlStr, "<c:ser>")
	iLbls := strings.Index(xmlStr, "<c:dLbls>")
	iAx := strings.Index(xmlStr, "<c:axId")
	if !(iStyle < iSer && iSer < iLbls && iLbls < iAx) {
		t.Errorf("radar element order wrong: %d %d %d %d", iStyle, iSer, iLbls, iAx)
	}

	ch := loadFirstChart(t, path)
	if ch.Type != cells_foss.ChartTypeRadar || ch.RadarStyle != "marker" {
		t.Errorf("Type=%q RadarStyle=%q", ch.Type, ch.RadarStyle)
	}
	if len(ch.Series) != 2 {
		t.Errorf("series = %d, want 2", len(ch.Series))
	}
	if ch.XAxis == nil || ch.XAxis.Title != "Phase" {
		t.Errorf("XAxis = %+v", ch.XAxis)
	}
	if ch.DataLabels == nil || !ch.DataLabels.ShowValue {
		t.Errorf("DataLabels = %+v", ch.DataLabels)
	}
}

func TestChart_DataLabelsOnBar(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	chart := &cells_foss.Chart{
		Type: cells_foss.ChartTypeBar,
		Series: []*cells_foss.ChartSeries{
			{Categories: "A2:A5", Values: "B2:B5"},
		},
		DataLabels: &cells_foss.ChartDataLabels{ShowValue: true, ShowSeriesName: true},
		Width:      400,
		Height:     300,
	}
	path, xmlStr := saveChartWorkbook(t, wb, chart)
	assertContains(t, xmlStr, `<c:showVal val="1"/>`, "showVal")
	assertContains(t, xmlStr, `<c:showSerName val="1"/>`, "showSerName")
	// dLbls sits between the series and gapWidth/axId in CT_BarChart.
	iSer := strings.Index(xmlStr, "</c:ser>")
	iLbls := strings.Index(xmlStr, "<c:dLbls>")
	iAx := strings.Index(xmlStr, "<c:axId")
	if !(iSer < iLbls && iLbls < iAx) {
		t.Errorf("bar dLbls position wrong: %d %d %d", iSer, iLbls, iAx)
	}

	ch := loadFirstChart(t, path)
	if ch.DataLabels == nil || !ch.DataLabels.ShowValue || !ch.DataLabels.ShowSeriesName {
		t.Errorf("DataLabels = %+v", ch.DataLabels)
	}
}

func TestChart_UnknownTypeRejected(t *testing.T) {
	wb := cells_foss.NewWorkbook()
	err := wb.Worksheets[0].AddChart(&cells_foss.Chart{
		Type:   cells_foss.ChartType("bubble"),
		Series: []*cells_foss.ChartSeries{{Categories: "A1:A2", Values: "B1:B2"}},
		Width:  100, Height: 100,
	})
	if err == nil {
		t.Error("unsupported chart type must be rejected by AddChart")
	}
}
