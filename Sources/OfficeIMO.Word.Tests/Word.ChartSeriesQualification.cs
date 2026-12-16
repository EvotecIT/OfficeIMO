using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public class WordChartSeriesQualificationTests {
    [Theory]
    [InlineData(WordChartBarGrouping.Stacked)]
    [InlineData(WordChartBarGrouping.PercentStacked)]
    public void AuthoredStackedBarsKeepOverlapAndRemainProjectable(WordChartBarGrouping grouping) {
        using var document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        chart.AddCategories(new System.Collections.Generic.List<string> { "A", "B" });
        chart.AddBar("Results", new[] { 1, 2 }, OfficeColor.Blue);
        chart.BarGrouping = grouping;
        C.BarChart Native() => WordChartXml.Read(chart).Descendants<C.BarChart>().Single();
        Assert.Equal(100, Native().GetFirstChild<C.Overlap>()!.Val!.Value);
        Assert.True(chart.TryGetSnapshot(out _));
        chart.BarGrouping = WordChartBarGrouping.Clustered;
        Assert.Equal(0, Native().GetFirstChild<C.Overlap>()!.Val!.Value);
        chart.BarGrouping = grouping;
        chart.BarGrouping = null;
        Assert.Equal(0, Native().GetFirstChild<C.Overlap>()!.Val!.Value);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void OfficeSnapshot_HidesLegendByPlottedOrdinal() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("First", new[] { 1d }), new OfficeSeries("Second", new[] { 2d }) }));
        WordChartXml.Edit(document, chart, space => {
            C.Chart native = space.GetFirstChild<C.Chart>()!;
            native.Descendants<C.LineChartSeries>().First().Index!.Val = 5;
            native.GetFirstChild<C.Legend>()!.AddChild(
                new C.LegendEntry(new C.Index { Val = 0 }, new C.Delete { Val = true }), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.False(snapshot.Data.Series[0].ShowInLegend);
        Assert.True(snapshot.Data.Series[1].ShowInLegend);
    }

    [Fact]
    public void OfficeSnapshot_RejectsDistinctCategoryAxesInOneGroup() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Columns", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = OfficeChartType.ColumnClustered },
                new OfficeSeries("Line", new[] { 3d, 4d }) { ShowMarkers = true, ChartType = OfficeChartType.Line } }));
        WordChartXml.Edit(document, chart, space => {
            C.PlotArea plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            C.CategoryAxis second = (C.CategoryAxis)plot.GetFirstChild<C.CategoryAxis>()!.CloneNode(true);
            second.AxisId!.Val = 700001;
            plot.GetFirstChild<C.LineChart>()!.GetFirstChild<C.AxisId>()!.Val = 700001;
            plot.Append(second);
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UpdatingAreaSeriesCanRestoreAnInheritedOutline(bool zeroWidth) {
        OfficeChartData Data(bool connectLine) => new(new[] { "A", "B" }, new[] {
            new OfficeSeries("Area", new[] { 1d, 2d }) {
                ShowMarkers = false,
                ConnectLine = connectLine
            }
        });
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Area,Data(false));
        static A.Outline OutlineOf(C.ChartSpace space) => space.Descendants<C.AreaChartSeries>().Single()
            .GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
        A.Outline Outline() => OutlineOf(WordChartXml.Read(chart));
        Assert.NotNull(Outline().GetFirstChild<A.NoFill>());
        if (zeroWidth) WordChartXml.Edit(document, chart, space => OutlineOf(space).Width = 0);
        chart.Data(OfficeChartType.Area, Data(true));
        Assert.Null(Outline().GetFirstChild<A.NoFill>());
        Assert.NotEqual(0, Outline().Width?.Value);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.True(snapshot.Data.Series[0].ConnectLine);
    }

    [Theory]
    [InlineData(OfficeChartType.Area)]
    [InlineData(OfficeChartType.AreaStacked)]
    [InlineData(OfficeChartType.AreaStacked100)]
    public void Snapshot_MapsHiddenAreaOutlinesToFillOnlyGeometry(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(kind,new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 2d }) { Color = OfficeColor.Parse("#123456") } }));
        // New series carry no outline of their own; add the hidden one under test.
        WordChartXml.Edit(document, chart, space => {
            var properties = space.Descendants<C.AreaChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!;
            var outline = properties.GetFirstChild<A.Outline>() ?? properties.AppendChild(new A.Outline());
            outline.RemoveAllChildren(); outline.Append(new A.NoFill());
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.False(Assert.Single(snapshot.Data.Series).ConnectLine);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
        var area = Assert.Single(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Polygon &&
            shape.Shape.FillColor == OfficeColor.Parse("#123456") && shape.Shape.Height > 50);
        Assert.Null(area.Shape.StrokeColor);
    }
    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    public void Snapshot_RejectsPerPointPictureMarkers(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(kind,new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 2d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null
            } }));
        WordChartXml.Edit(document, chart, space => {
            var series = space.Descendants<OpenXmlCompositeElement>().Single(item => item.LocalName == "ser");
            series.InsertBefore(new C.DataPoint(new C.Index { Val = 0 },
                new C.Marker(new C.Symbol { Val = C.MarkerStyleValues.Picture })), (OpenXmlElement?)series.GetFirstChild<C.CategoryAxisData>() ?? series.GetFirstChild<C.XValues>());
        });
        Assert.False(chart.TryGetSnapshot(out _));
    }
    [Fact]
    public void Snapshot_PreservesFilledSeriesOutlineAndPointOverrides() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Values", new[] { 1d, 2d }) { Color = OfficeColor.Parse("#123456") } }));
        WordChartXml.Edit(document, chart, space => {
            var series = space.Descendants<C.BarChartSeries>().Single();
            var properties = series.GetFirstChild<C.ChartShapeProperties>()!;
            var outline = properties.GetFirstChild<A.Outline>() ?? properties.AppendChild(new A.Outline());
            outline.AddChild(new A.SolidFill(new A.RgbColorModelHex { Val = "ABCDEF" }), true);
            outline.Width = 25400;
            series.InsertBefore(new C.DataPoint(new C.Index { Val = 1 },
                new C.ChartShapeProperties(new A.NoFill(), new A.Outline(new A.NoFill()))), series.GetFirstChild<C.Values>());
        });
        Assert.True(chart.TryGetSnapshot(out var snapshot));
        var shared = snapshot.Data.Series.Single().ToOfficeSeries();
        var styles = shared.PointStyles!;
        Assert.Equal(OfficeColor.Parse("#ABCDEF"), shared.SeriesStyle!.OutlineColor);
        Assert.Equal(2d, shared.SeriesStyle.OutlineWidth?.ToPoints());
        Assert.True(styles[1]!.NoFill);
        Assert.False(styles[1]!.ShowOutline);
    }
    [Theory]
    [InlineData(OfficeChartType.ColumnStacked)]
    [InlineData(OfficeChartType.Scatter)]
    public void Snapshot_PreservesNativePlottingOrder(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(kind,new OfficeChartData(new[] { "1" }, new[] {
            new OfficeSeries("First", new[] { 10d }) { XValues = kind == OfficeChartType.Scatter ? new[] { 1d } : null },
            new OfficeSeries("Second", new[] { 20d }) { XValues = kind == OfficeChartType.Scatter ? new[] { 2d } : null } }));
        WordChartXml.Edit(document, chart, space => {
            var orders = space.Descendants<C.Order>().ToArray();
            orders[0].Val = 1; orders[1].Val = 0;
        });
        Assert.True(chart.TryGetSnapshot(out var snapshot));
        Assert.Equal(new[] { "Second", "First" }, snapshot.Data.Series.Select(s => s.Name));
    }

    [Theory]
    [InlineData(false, "gradient")]
    [InlineData(false, "compound")]
    [InlineData(false, "customDash")]
    [InlineData(true, "gradient")]
    [InlineData(true, "compound")]
    [InlineData(true, "customDash")]
    [InlineData(true, "marker")]
    [InlineData(true, "miterLimit")]
    public void Snapshot_RejectsUnrepresentedNativeAppearance(bool point, string appearance) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(appearance == "marker" ? OfficeChartType.Line : OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 1d }) }));
        WordChartXml.Edit(document, chart, space => {
            var series = space.Descendants<OpenXmlCompositeElement>().Single(item => item.LocalName == "ser");
            var properties = new C.ChartShapeProperties();
            if (appearance == "gradient") properties.Append(new A.GradientFill());
            if (appearance == "compound") properties.Append(new A.Outline { CompoundLineType = A.CompoundLineValues.Double });
            if (appearance == "customDash") properties.Append(new A.Outline(new A.CustomDash()));
            if (appearance == "miterLimit") properties.Append(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "445566" }), new A.Miter { Limit = 500000 }));
            if (point) {
                var item = new C.DataPoint(new C.Index { Val = 0 });
                if (appearance == "marker") item.Append(new C.Marker(new C.Symbol { Val = C.MarkerStyleValues.Picture }));
                else item.Append(properties);
                series.InsertBefore(item, series.GetFirstChild<C.Values>());
            } else {
                series.GetFirstChild<C.ChartShapeProperties>()?.Remove();
                series.AddChild(properties, true);
            }
        });
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.False(chart.TryGetSnapshot(out _));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
    }
}
