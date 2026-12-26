using OfficeIMO;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartSmallSizesTests {
    public static TheoryData<OfficeChartType> Kinds() {
        var kinds = new TheoryData<OfficeChartType>();
        foreach (OfficeChartType kind in Enum.GetValues(typeof(OfficeChartType))) kinds.Add(kind);
        return kinds;
    }

    [Theory]
    [MemberData(nameof(Kinds))]
    public void ChartsOfAnySizeAreDrawn(OfficeChartType kind) {
        double[] values = { 4D, 9D, 2D };
        bool points = kind is OfficeChartType.Scatter or OfficeChartType.Bubble;
        var series = new List<OfficeSeries> {
            new OfficeSeries("North region", values) { XValues = points ? new[] { 1D, 2D, 3D } : null, BubbleSizes = kind == OfficeChartType.Bubble ? values : null }
        };
        if (!points && kind is not (OfficeChartType.Pie or OfficeChartType.Funnel)) series.Add(new OfficeSeries("South region", new[] { 3D, 1D, 6D }) { MarkerSize = OfficeLength.Points(12D) });
        var data = new OfficeChartData(new[] { "January", "February", "March" }, series);
        var outer = new OfficeChartManualLayout(0.1D, 0.1D, 0.8D, 0.8D, OfficeChartLayoutMode.Edge, OfficeChartLayoutMode.Edge, target: OfficeChartLayoutTarget.Outer);
        foreach ((double width, double height) in new[] { (1D, 1D), (8D, 90D), (40D, 28D), (28D, 40D), (90D, 8D), (60D, 60D), (140D, 90D) })
            foreach (bool legend in new[] { false, true })
                foreach (OfficeChartDataLabelPosition? labels in new OfficeChartDataLabelPosition?[] { null, OfficeChartDataLabelPosition.OutsideEnd, OfficeChartDataLabelPosition.BestFit })
                    foreach (OfficeChartManualLayout? placed in new[] { null, outer })
                        foreach (bool office in new[] { false, true }) {
                            var layout = new OfficeChartLayout {
                                ShowLegend = legend, ShowMarkers = true, ShowDataLabels = labels != null, ShowDataLabelCategoryNames = true, ShowDataLabelValues = true, ShowDataLabelLeaderLines = kind == OfficeChartType.Pie,
                                DataLabelPosition = labels ?? OfficeChartDataLabelPosition.BestFit, VerticalAxisDisplayUnitLabel = "Thousands", PlotAreaLayout = placed,
                                PlotDetails = office ? new OfficeChartPlotDetails { OfficeAxisSteps = true } : null
                            };
                            var snapshot = new OfficeChartSnapshot(kind, data) { Name = "Small", Title = "Sales", Width = OfficeLength.Points(width), Height = OfficeLength.Points(height), Layout = layout };
                            Exception? failure = Record.Exception(() => {
                                OfficeDrawing chart = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
                                // Slides, sheets and pages place the chart in their own drawing, which takes nothing outside its bounds.
                                new OfficeDrawing(chart.Width, chart.Height).AddDrawing(chart, 0D, 0D);
                            });
                            Assert.True(failure == null, $"{width} x {height}, legend {legend}, labels {labels}, placed {placed != null}, office {office}: {failure}");
                        }
    }
}
