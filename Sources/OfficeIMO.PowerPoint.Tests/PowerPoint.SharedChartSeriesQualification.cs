using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public class PowerPointSharedChartSeriesQualificationTests {
    [Fact]
    public void NativeUpdate_KeepsPointFormattingWithPlottedSeriesOrder() {
        using var presentation = PowerPointDocument.Create();
        var chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] {
                new OfficeSeries("First", new[] { 1d }),
                new OfficeSeries("Second", new[] { 2d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.BarChartSeries[] native = space
                .Descendants<C.BarChartSeries>().ToArray();
            native[0].Index!.Val = 5; native[0].Order!.Val = 1;
            native[1].Index!.Val = 7; native[1].Order!.Val = 0;
            native[0].AddChild(new C.DataPoint(new C.Index { Val = 0 },
                new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" }))), true);
            native[1].AddChild(new C.DataPoint(new C.Index { Val = 0 },
                new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "0000FF" }))), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot before));
        Assert.Equal(new[] { "Second", "First" }, before.Data.Series.Select(series => series.Name));
        chart.UpdateData(before.Data);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot after));
        Assert.Equal(new[] { "Second", "First" }, after.Data.Series.Select(series => series.Name));
        Assert.Equal(OfficeColor.FromRgb(0, 0, 255), after.Data.Series[0].PointStyles![0]!.FillColor);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), after.Data.Series[1].PointStyles![0]!.FillColor);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void NativeUpdate_PreservesUnresolvedPointColorWhenOnlyDataChanges() {
        using var presentation = PowerPointDocument.Create();
        var chart = presentation.AddSlide().AddChart(OfficeChartType.Pie,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 1d }) }));
        var point = new C.DataPoint(new C.Index { Val = 0 },
            new C.ChartShapeProperties(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.PhColor })));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.PieChartSeries series = space
                .Descendants<C.PieChartSeries>().Single();
            series.AddChild(point, true);
        });
        string appearance = point.OuterXml;
        chart.UpdateData(new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 2d }) }));
        var series = PowerPointPackageFixture.ReadChartSpace(chart)
            .Descendants<C.PieChartSeries>().Single();
        Assert.Equal(appearance, series.GetFirstChild<C.DataPoint>()!.OuterXml);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_QualifiesZeroWidthPointOutlineVisibility(bool hidden) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var chart = presentation.AddSlide().AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 2d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants<C.PieChartSeries>().Single();
            var outline = new A.Outline { Width = 0 };
            if (hidden) outline.Append(new A.NoFill());
            else outline.Append(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" }));
            series.AddChild(new C.DataPoint(new C.Index { Val = 0 }, new C.ChartShapeProperties(outline)), true);
        });
        Assert.Equal(hidden, chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void NativeUpdate_PreservesUnspecifiedRadarMarkerShape() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var chart = presentation.AddSlide().AddChart(OfficeChartType.Radar, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Values", new[] { 2d }) }));
        chart.SetSeriesMarker(0, OfficeChartMarkerShape.Diamond, size: OfficeLength.Points(9));

        chart.UpdateData(new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Values", new[] { 3d }) }));

        var series = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.RadarChartSeries>().Single();
        Assert.Equal(C.MarkerStyleValues.Diamond, series.GetFirstChild<C.Marker>()!.Symbol!.Val!.Value);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(OfficeChartMarkerShape.Diamond, Assert.Single(snapshot.Data.Series).MarkerShape);
    }

    [Fact]
    public void Snapshot_RejectsExplicitZeroWidthBubbleOutline() {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var chart = presentation.AddSlide().AddChart(OfficeChartType.Bubble, new OfficeChartData(new[] { "1" }, new[] {
            OfficeSeries.CreateBubble("Values", new[] { 1d }, new[] { 2d }, new[] { 3d }, OfficeColor.Parse("#123456")) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var properties = space.Descendants<C.BubbleChartSeries>().Single().ChartShapeProperties!;
            var outline = properties.GetFirstChild<A.Outline>()!;
            outline.RemoveAllChildren(); outline.Append(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" })); outline.Width = 0;
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(OfficeChartType.Line, false)]
    [InlineData(OfficeChartType.Scatter, false)]
    [InlineData(OfficeChartType.Line, true)]
    [InlineData(OfficeChartType.ColumnClustered, false)]
    public void Snapshot_RejectsExplicitZeroWidthVisibleOutlines(OfficeChartType kind, bool marker) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var chart = presentation.AddSlide().AddChart(kind, new OfficeChartData(new[] { "1" }, new[] {
            new OfficeSeries("Values", new[] { 2d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d } : null,
                Color = OfficeColor.Parse("#123456")
            } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants().OfType<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(item => item.LocalName == "ser");
            if (marker) series.GetFirstChild<C.Marker>()!.AddChild(new C.ChartShapeProperties(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" })) { Width = 0 }), true);
            else {
                var properties = series.GetFirstChild<C.ChartShapeProperties>()!;
                var outline = properties.GetFirstChild<A.Outline>() ?? properties.AppendChild(new A.Outline());
                outline.RemoveAllChildren();
                outline.Append(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" }));
                outline.Width = 0;
            }
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(false, OfficeChartType.ColumnClustered)]
    [InlineData(true, OfficeChartType.ColumnClustered)]
    [InlineData(false, OfficeChartType.Bubble)]
    [InlineData(true, OfficeChartType.Bubble)]
    public void NativeUpdate_PreservesUnprojectablePointAppearance(bool marker, OfficeChartType kind) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var initial = kind == OfficeChartType.Bubble ? OfficeSeries.CreateBubble("Values", new[] { 1d }, new[] { 1d }, new[] { 5d }) : new OfficeSeries("Values", new[] { 1d });
        var chart = presentation.AddSlide().AddChart(kind, new OfficeChartData(new[] { "A" }, new[] { initial }));
        string appearance = string.Empty;
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants().OfType<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(item => item.LocalName == "ser");
            var point = new C.DataPoint(new C.Index { Val = 0 });
            if (marker) point.AddChild(new C.Marker(new C.Symbol { Val = C.MarkerStyleValues.Diamond }), true);
            else point.AddChild(new C.ChartShapeProperties(new A.GradientFill(new A.GradientStopList(
                new A.GradientStop(new A.RgbColorModelHex { Val = "FF0000" }) { Position = 0 },
                new A.GradientStop(new A.RgbColorModelHex { Val = "0000FF" }) { Position = 100000 }))), true);
            series.AddChild(point, true);
            appearance = point.OuterXml;
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        var updated = kind == OfficeChartType.Bubble ? OfficeSeries.CreateBubble("Values", new[] { 1d }, new[] { 2d }, new[] { 10d }) : new OfficeSeries("Values", new[] { 2d });
        chart.UpdateData(new OfficeChartData(new[] { "A" }, new[] { updated }));
        var series = PowerPointPackageFixture.ReadChartSpace(chart).Descendants().OfType<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(item => item.LocalName == "ser");
        Assert.Equal(appearance, series.GetFirstChild<C.DataPoint>()!.OuterXml);
        Assert.Equal("2", ((DocumentFormat.OpenXml.OpenXmlElement?)series.GetFirstChild<C.Values>() ?? series.GetFirstChild<C.YValues>())!.Descendants<C.NumericValue>().Single().Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_IgnoresDormantMarkerOnlyLineDash(bool cap) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var chart = presentation.AddSlide().AddChart(OfficeChartType.Scatter, new OfficeChartData(new[] { "1" }, new[] {
            new OfficeSeries("Values", new[] { 2d }) { XValues = new[] { 1d }, ShowMarkers = true, ConnectLine = false } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants<C.ScatterChartSeries>().Single();
            var properties = series.GetFirstChild<C.ChartShapeProperties>()!;
            var outline = properties.GetFirstChild<A.Outline>()!;
            outline.AddChild(new A.PresetDash { Val = A.PresetLineDashValues.SystemDash }, true);
            if (cap) outline.CapType = A.LineCapValues.Round;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.False(snapshot.Data.Series.Single().ConnectLine);
    }
    [Theory]
    [InlineData(OfficeChartType.ColumnStacked)]
    [InlineData(OfficeChartType.Scatter)]
    [InlineData(OfficeChartType.Line)]
    public void Snapshot_PreservesPlottingOrderAcrossNativeLayers(OfficeChartType kind) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        bool mixed = kind == OfficeChartType.Line;
        var chart = presentation.AddSlide().AddChart(kind, new OfficeChartData(new[] { "1" }, new[] {
            new OfficeSeries("First", new[] { 10d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d } : null,
                ShowMarkers = true,
                ChartType = mixed ? OfficeChartType.ColumnClustered : kind
            },
            new OfficeSeries("Second", new[] { 20d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 2d } : null,
                ShowMarkers = true,
                ChartType = kind
            } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var native = space;
            var orders = native.Descendants<C.Order>().ToArray();
            orders[0].Val = 1; orders[1].Val = 0;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(new[] { "Second", "First" }, snapshot.Data.Series.Select(s => s.Name));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_RejectsSeriesAndPointGradients(bool point) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var chart = presentation.AddSlide().AddChart(OfficeChartType.Pie,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 1d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var native = space;
            var series = native.Descendants<C.PieChartSeries>().Single();
            var properties = new C.ChartShapeProperties(new A.GradientFill());
            if (point) series.InsertBefore(new C.DataPoint(new C.Index { Val = 0 }, properties), series.GetFirstChild<C.Values>());
            else { series.GetFirstChild<C.ChartShapeProperties>()?.Remove(); series.AddChild(properties, true); }
        });
        string before = PowerPointPackageFixture.ReadChartSpace(chart).OuterXml;
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        Assert.Equal(before, PowerPointPackageFixture.ReadChartSpace(chart).OuterXml);
    }

    [Theory]
    [InlineData(OfficeChartType.Line, false)]
    [InlineData(OfficeChartType.Line, true)]
    [InlineData(OfficeChartType.Pie, false)]
    [InlineData(OfficeChartType.Pie, true)]
    public void Snapshot_AcceptsDefaultNativeOutlineAttributes(OfficeChartType kind, bool pointOrMarker) {
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        var chart = presentation.AddSlide().AddChart(kind,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 1d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants()
                .OfType<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(item => item.LocalName == "ser");
            A.Outline outline;
            if (kind == OfficeChartType.Pie && pointOrMarker) {
                outline = new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" }));
                series.AddChild(new C.DataPoint(new C.Index { Val = 0 }, new C.ChartShapeProperties(outline)), true);
            } else if (kind == OfficeChartType.Line && pointOrMarker) {
                outline = new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" }));
                series.GetFirstChild<C.Marker>()!.AddChild(new C.ChartShapeProperties(outline), true);
            } else {
                var properties = series.GetFirstChild<C.ChartShapeProperties>();
                if (properties == null) {
                    properties = new C.ChartShapeProperties();
                    series.AddChild(properties, true);
                }
                outline = properties.GetFirstChild<A.Outline>()!;
                if (outline == null) {
                    outline = new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" }));
                    properties.AddChild(outline, true);
                }
            }
            outline.CapType = A.LineCapValues.Flat;
            outline.Alignment = A.PenAlignmentValues.Center;
            outline.CompoundLineType = A.CompoundLineValues.Single;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }
}
