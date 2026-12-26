using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartAppearanceIntegrityTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SharedReader_QualifiesEffectiveGroupSmoothingBeforeProjection(bool overrideWithStraightLine) {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Line", new[] { 1d, 2d }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var layer = space.Descendants<C.LineChart>().Single();
            layer.AddChild(new C.Smooth { Val = true }, true);
            var series = layer.Elements<C.LineChartSeries>().Single();
            series.GetFirstChild<C.Smooth>()?.Remove();
            if (overrideWithStraightLine) series.AddChild(new C.Smooth { Val = false }, true);
        });
        using var bytes = new MemoryStream(document.ToBytes());
        using var reopened = PowerPointDocument.Load(bytes);
        Assert.True(reopened.Slides.Single().Charts.Single().TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(!overrideWithStraightLine, snapshot.Data.Series.Single().LineDetails?.Smooth == true);
        Assert.Empty(reopened.ValidateWithSchema());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SharedReader_InheritsGroupMarkerAndConnectionVisibilityAcrossSaveReopen(int mode) {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(mode == 0 ? OfficeChartType.Line : OfficeChartType.Scatter,
            new OfficeChartData(new[] { "1", "2" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) { XValues = mode == 0 ? null : new[] { 1d, 2d } } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            if (mode == 0) plot.GetFirstChild<C.LineChart>()!.AddChild(new C.ShowMarker { Val = false }, true);
            else plot.GetFirstChild<C.ScatterChart>()!.ScatterStyle!.Val = mode == 1 ? C.ScatterStyleValues.Line : C.ScatterStyleValues.Marker;
            plot.Descendants<C.Marker>().Single().Remove();
        });
        using var bytes = new MemoryStream(document.ToBytes());
        using var reopened = PowerPointDocument.Load(bytes);
        Assert.True(reopened.Slides.Single().Charts.Single().TryGetOfficeSnapshot(out var snapshot));
        var series = snapshot.Data.Series.Single();
        // Office draws automatic markers on a line series without its own c:marker, whatever the group flag says.
        Assert.Equal(mode != 1, series.ShowMarkers);
        Assert.Equal(mode != 2, series.ConnectLine);
        Assert.Empty(reopened.ValidateWithSchema());
    }

    [Fact]
    public void SharedReader_RejectsTheAggregateCacheBudgetAcrossMixedLayers() {
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Line", new[] { 1d, 2d }),
            new OfficeSeries("Columns", new[] { 3d, 4d }) { ShowMarkers = true, ChartType = OfficeChartType.ColumnClustered } }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            foreach (var count in plot.Descendants<C.PointCount>()) count.Val = 50000;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var bounded));
        Assert.Equal(2, bounded.Data.Series.Count);
        PowerPointPackageFixture.EditChartSpace(chart, space =>
            space.Descendants<C.LineChartSeries>().Single().GetFirstChild<C.Values>()!.Descendants<C.PointCount>().Single().Val = 50001);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        Assert.Empty(document.ValidateWithSchema());
    }

    [Fact]
    public void SharedReader_ReportsUnmappedDashWhileKeepingNativeDataUpdatesAvailable() {
        using PowerPointDocument document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) {
            Color = OfficeColor.Parse("#168A56")
        } });
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, data);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var outline = space.Descendants<C.LineChartSeries>().Single().GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
            outline.AddChild(new A.PresetDash { Val = A.PresetLineDashValues.LargeDash }, true);
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        chart.UpdateData(data);
        Assert.Equal(A.PresetLineDashValues.LargeDash,
            PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.LineChartSeries>().Single().GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!.GetFirstChild<A.PresetDash>()!.Val!.Value);
        Assert.Empty(document.ValidateWithSchema());
    }

    [Fact]
    public void SharedReader_PreservesMarkerAppearanceAndSeriesDash() {
        using PowerPointDocument document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) {
            Color = OfficeColor.Parse("#168A56"),
            ShowMarkers = true,
            MarkerSize = global::OfficeIMO.OfficeLength.Points(9),
            MarkerShape = OfficeChartMarkerShape.Diamond,
            MarkerOutlineColor = OfficeColor.Parse("#333333"),
            MarkerOutlineWidth = global::OfficeIMO.OfficeLength.Points(2),
            StrokeWidth = global::OfficeIMO.OfficeLength.Points(3),
            StrokeDashStyle = OfficeStrokeDashStyle.Dash
        } });
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, data);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        var series = snapshot.Data.Series.Single();
        Assert.Equal(9, series.MarkerSize?.ToPoints());
        Assert.Equal(OfficeChartMarkerShape.Diamond, series.MarkerShape);
        Assert.Equal(OfficeColor.Parse("#333333"), series.MarkerOutlineColor);
        Assert.Equal(2d, series.MarkerOutlineWidth?.ToPoints());
        Assert.Equal(3d, series.StrokeWidth?.ToPoints());
        Assert.Equal(OfficeStrokeDashStyle.Dash, series.StrokeDashStyle);
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Radar)]
    [InlineData(OfficeChartType.Scatter)]
    public void SharedAppearance_PowerPointRestoresLineAndReplacesImportedMarkerFill(OfficeChartType kind) {
        OfficeChartData Data(bool connect, OfficeColor? color = null) => new OfficeChartData(new[] { "1", "2" },
            new[] { new OfficeSeries("Status", new[] { 1d, 2d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null,
                Color = color,
                ShowMarkers = true,
                ConnectLine = connect,
                MarkerSize = global::OfficeIMO.OfficeLength.Points(1)
            } });
        using PowerPointDocument document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(kind, Data(false));
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot disabled));
        Assert.False(disabled.Data.Series.Single().ConnectLine);
        chart.UpdateData(Data(true));
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot enabled));
        Assert.True(enabled.Data.Series.Single().ConnectLine);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(e => e.LocalName == "ser");
            Assert.Null(series.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!.GetFirstChild<A.NoFill>());
            series.GetFirstChild<C.Marker>()!.AddChild(new C.ChartShapeProperties(new A.NoFill()), true);
        });
        chart.UpdateData(Data(true, OfficeColor.Parse("#168A56")));
        var series = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(e => e.LocalName == "ser");
        Assert.Null(series.GetFirstChild<C.Marker>()!.ChartShapeProperties!.GetFirstChild<A.NoFill>());
        Assert.Equal((byte)2, series.GetFirstChild<C.Marker>()!.Size!.Val!.Value);
        Assert.Empty(document.ValidateWithSchema());
        using var bytes = new MemoryStream(document.ToBytes());
        using PowerPointDocument reopened = PowerPointDocument.Load(bytes);
        Assert.Empty(reopened.ValidateWithSchema());
    }
}
