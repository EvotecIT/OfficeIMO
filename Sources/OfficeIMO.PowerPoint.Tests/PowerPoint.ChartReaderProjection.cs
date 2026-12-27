using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartReaderProjectionTests {
    [Fact]
    public void Snapshot_HidesLegendByPlottedOrdinalWhenNativeSeriesIndexesDiffer() {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("First", new[] { 1d }), new OfficeSeries("Second", new[] { 2d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.Chart native = space.GetFirstChild<C.Chart>()!;
            native.Descendants<C.LineChartSeries>().First().Index!.Val = 5;
            C.Legend legend = native.GetFirstChild<C.Legend>()!;
            legend.AddChild(new C.LegendEntry(new C.Index { Val = 0 }, new C.Delete { Val = true }), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.False(snapshot.Data.Series[0].ShowInLegend);
        Assert.True(snapshot.Data.Series[1].ShowInLegend);
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Radar)]
    public void Snapshot_UsesNativeDefaultForExplicitMarkersWithoutSize(OfficeChartType kind) {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(kind, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 2d }) { ShowMarkers = true } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.Marker marker = space
                .Descendants<C.Marker>().First();
            marker.GetFirstChild<C.Size>()?.Remove();
            Assert.NotNull(marker.Symbol);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(5, snapshot.Data.Series.Single().MarkerSize?.ToPoints());
    }

    [Fact]
    public void Snapshot_RejectsDistinctCategoryAxesInOneAxisGroup() {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Columns", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = OfficeChartType.ColumnClustered },
                new OfficeSeries("Line", new[] { 3d, 4d }) { ShowMarkers = true, ChartType = OfficeChartType.Line } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.PlotArea plot = space
                .GetFirstChild<C.Chart>()!.PlotArea!;
            C.CategoryAxis original = plot.GetFirstChild<C.CategoryAxis>()!;
            C.CategoryAxis second = (C.CategoryAxis)original.CloneNode(true);
            second.AxisId!.Val = 700001;
            plot.GetFirstChild<C.LineChart>()!.GetFirstChild<C.AxisId>()!.Val = 700001;
            plot.Append(second);
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Radar)]
    [InlineData(OfficeChartType.Scatter)]
    public void Snapshot_RejectsPictureMarkers(OfficeChartType kind) {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(kind, new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 2d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null
            } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var marker = space.Descendants<C.Marker>().Single();
            marker.Symbol!.Val = C.MarkerStyleValues.Picture;
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_InheritsRadarMarkerVisibility(bool markers) {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.Radar, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var layer = space.Descendants<C.RadarChart>().Single();
            layer.RadarStyle!.Val = markers ? C.RadarStyleValues.Marker : C.RadarStyleValues.Standard;
            layer.Elements<C.RadarChartSeries>().Single().GetFirstChild<C.Marker>()!.Remove();
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(markers, snapshot.Data.Series.Single().ShowMarkers);
    }
    [Fact]
    public void MixedSnapshot_RejectsAggregatePaddingExpansionAcrossLayers() {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Long", new[] { 1d }), new OfficeSeries("Short", new[] { 2d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var original = plot.GetFirstChild<C.LineChart>()!;
            original.Elements<C.LineChartSeries>().First().GetFirstChild<C.Values>()!.Descendants<C.PointCount>().Single().Val = 25000;
            for (uint layerIndex = 1; layerIndex < 3; layerIndex++) {
                var copy = (C.LineChart)original.CloneNode(true);
                uint position = layerIndex * 2;
                foreach (var series in copy.Elements<C.LineChartSeries>()) { series.Index!.Val = position; series.Order!.Val = position++; }
                plot.InsertBefore(copy, original);
            }
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void MixedSnapshot_RejectsDifferentCategoryNamesWithoutDroppingSeries() {
        using var document = PowerPointDocument.Create();
        PowerPointChart chart = AddColumnAndLineChart(document, line =>
            line.GetFirstChild<C.CategoryAxisData>()!.Descendants<C.StringPoint>().Last().NumericValue!.Text = "Different");

        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void MixedSnapshot_IsAsLongAsItsLongestSeries() {
        using var document = PowerPointDocument.Create();
        PowerPointChart chart = AddColumnAndLineChart(document, line => {
            line.GetFirstChild<C.Values>()!.Descendants<C.PointCount>().Single().Val = 3;
            line.GetFirstChild<C.CategoryAxisData>()!.Descendants<C.PointCount>().Single().Val = 3;
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));

        Assert.Equal(new[] { "A", "B", "" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 1d, 2d, double.NaN }, snapshot.Data.Series.Single(series => series.Name == "Columns").Values);
    }

    [Theory]
    [InlineData(1U, 1)] // the line ends before the axis: Office draws nothing after it
    [InlineData(2U, 2)] // the second cell is empty: Office draws a point at zero
    public void BlanksShownAsZeroAddNoPointPastTheEndOfASeries(uint length, int markers) {
        using var document = PowerPointDocument.Create();
        PowerPointChart chart = AddColumnAndLineChart(document, line => {
            C.NumberingCache values = line.GetFirstChild<C.Values>()!.Descendants<C.NumberingCache>().Single();
            values.Elements<C.NumericPoint>().Last().Remove();
            values.PointCount!.Val = length;
            line.GetFirstChild<C.CategoryAxisData>()!.Remove();
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        OfficeSeries[] series = snapshot.Data.Series.Select(item => item.Name == "Line" ? item with { Color = OfficeColor.Red, MarkerShape = OfficeChartMarkerShape.Square } : item).ToArray();
        snapshot = new OfficeChartSnapshot(snapshot.ChartType, new OfficeChartData(snapshot.Data.Categories, series)) {
            Layout = new OfficeChartLayout { BlankDisplay = OfficeChartBlankDisplay.Zero, ShowLegend = false }
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);

        Assert.Equal(markers, drawing.Elements.OfType<OfficeDrawingShape>().Count(shape => shape.Shape.FillColor == OfficeColor.Red));
    }

    private static PowerPointChart AddColumnAndLineChart(PowerPointDocument document, Action<C.LineChartSeries> editLine) {
        PowerPointChart chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Columns", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = OfficeChartType.ColumnClustered },
            new OfficeSeries("Line", new[] { 3d, 4d }) { ShowMarkers = true, ChartType = OfficeChartType.Line } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => editLine(space.Descendants<C.LineChartSeries>().Single()));
        return chart;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MixedSnapshot_UsesTheRealCategoryCacheWhenAnotherLayerOmitsIt(bool firstLayerMissing) {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "North", "South" }, new[] {
                new OfficeSeries("Columns", new[] { 1d, 2d }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.ColumnClustered
                },
                new OfficeSeries("Line", new[] { 3d, 4d }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line
                }
            }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.ChartSpace native = space;
            if (firstLayerMissing)
                native.Descendants<C.BarChartSeries>().Single().GetFirstChild<C.CategoryAxisData>()!.Remove();
            else
                native.Descendants<C.LineChartSeries>().Single().GetFirstChild<C.CategoryAxisData>()!.Remove();
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(new[] { "North", "South" }, snapshot.Data.Categories);
        Assert.Equal(2, snapshot.Data.Series.Count);
    }

    [Fact]
    public void Snapshot_UsesLaterCategoryCacheWithoutTruncatingSeries() {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Short", new[] { 1d, 2d, 3d }), new OfficeSeries("Long", new[] { 4d, 5d, 6d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants<C.LineChartSeries>().ToArray();
            series[0].GetFirstChild<C.CategoryAxisData>()!.Remove();
            var cache = series[0].GetFirstChild<C.Values>()!.Descendants<C.NumberingCache>().Single();
            cache.PointCount!.Val = 1;
            foreach (var point in cache.Elements<C.NumericPoint>().Skip(1).ToArray()) point.Remove();
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(new[] { "A", "B", "C" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 1d, double.NaN, double.NaN }, snapshot.Data.Series[0].Values);
        Assert.Equal(new[] { 4d, 5d, 6d }, snapshot.Data.Series[1].Values);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_KeepsExplicitMarkerFillWithAutomaticConnectingLine(bool markersVisible) {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Line", new[] { 1d, 2d }) { Color = OfficeColor.Parse("#224466"), ShowMarkers = markersVisible } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants<C.LineChartSeries>().Single();
            series.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!.GetFirstChild<A.SolidFill>()!.Remove();
            series.GetFirstChild<C.Marker>()!.ChartShapeProperties!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val = "00FF00";
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        var appearance = snapshot.Data.Series.Single();
        Assert.Equal(markersVisible, appearance.ShowMarkers);
        if (markersVisible) Assert.All(appearance.PointColors!, color => Assert.Equal(OfficeColor.Parse("#00FF00"), color));
        Assert.NotEqual(OfficeColor.Parse("#00FF00"), appearance.Color);
    }

    [Fact]
    public void MixedSnapshot_ValidatesWholePlotBudgetBeforeReadingIndividualLayers() {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Columns", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = OfficeChartType.ColumnClustered },
            new OfficeSeries("Line", new[] { 3d, 4d }) { ShowMarkers = true, ChartType = OfficeChartType.Line } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            foreach (var cache in space.Descendants<C.NumberingCache>()) cache.PointCount!.Val = 60000;
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }
}
