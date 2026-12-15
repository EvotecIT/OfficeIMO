using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartSeriesPaintTests {
    [Fact]
    public void NativeSeriesFillAndOutlineRemainIndependent() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "SeriesPaint", "series-paint.pptx");
        for (int number = 0; number < 16; number++) {
            using var document = PowerPointDocument.Load(path);
            var chart = document.Slides[number].Charts.Single();
            Assert.True(chart.TryGetSnapshot(out var native, out var reason), reason);
            var snapshot = PowerPointChartSnapshotMapper.ToOfficeSnapshot(native, 640, 360);
            CheckPaint(snapshot!, number);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeRoundTripKeepsMarkerFillIndependentOfConnectingLine(bool pointOverride) {
        var series = new OfficeSeries("Paint", new[] { 2d, 4d }) {
            Color = OfficeColor.Blue,
            ShowMarkers = true,
            MarkerSize = global::OfficeIMO.OfficeLength.Points(10),
            MarkerShape = OfficeChartMarkerShape.Circle,
            StrokeDashStyle = OfficeStrokeDashStyle.Dash,
            SeriesStyle = new OfficeChartPointStyle(outlineColor: OfficeColor.Red, outlineWidth: global::OfficeIMO.OfficeLength.Points(3))
        };
        if (pointOverride) series = series with { PointStyles = new OfficeChartPointStyle?[] { new(fillColor: OfficeColor.Green), null } };
        using var document = PowerPointDocument.Create();
        document.AddSlide().AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] { series }));
        using var stream = new MemoryStream(document.ToBytes());
        using var reopened = PowerPointDocument.Load(stream);
        Assert.Empty(reopened.ValidateWithSchema());
        Assert.True(reopened.Slides[0].Charts.Single().TryGetOfficeSnapshot(out var snapshot));
        var drawing = OfficeChartDrawingRenderer.Render(snapshot);
        Assert.Contains(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == OfficeColor.Red && shape.Shape.StrokeWidth == 3 && shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.Dash);
        Assert.Contains(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Ellipse && shape.Shape.FillColor == OfficeColor.Blue);
        Assert.Equal(pointOverride, drawing.Shapes.Any(shape => shape.Shape.Kind == OfficeShapeKind.Ellipse && shape.Shape.FillColor == OfficeColor.Green));
        Assert.DoesNotContain(reopened.ConvertToPdfWithEvidence().Warnings, warning => warning.Code == "unsupported-chart");
    }

    private static void CheckPaint(OfficeChartSnapshot snapshot, int number) {
        bool fill = number % 4 < 2, outline = number % 2 == 0, line = number >= 12;
        var paint = Assert.Single(snapshot.Data.Series).SeriesStyle;
        Assert.NotNull(paint);
        Assert.Equal(!fill, paint.NoFill);
        Assert.Equal(outline, paint.ShowOutline);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
        Assert.Equal(fill && !line, drawing.Shapes.Any(shape => shape.Shape.FillColor == OfficeColor.Parse("#156082")));
        Assert.Equal(outline, drawing.Shapes.Any(shape => shape.Shape.StrokeColor == OfficeColor.Parse("#E97132") && shape.Shape.StrokeWidth == 3));
    }

    [Theory]
    [InlineData(OfficeChartType.Area, false)]
    [InlineData(OfficeChartType.Area, true)]
    [InlineData(OfficeChartType.Bubble, false)]
    [InlineData(OfficeChartType.Bubble, true)]
    [InlineData(OfficeChartType.ColumnClustered, false)]
    [InlineData(OfficeChartType.ColumnClustered, true)]
    [InlineData(OfficeChartType.Line, false)]
    [InlineData(OfficeChartType.Line, true)]
    public void NativeColourSetterKeepsExplicitOutlineAfterRemovingAutomaticFill(OfficeChartType kind, bool byName) {
        var series = kind == OfficeChartType.Bubble
            ? OfficeSeries.CreateBubble("Paint", new[] { 1d, 2d }, new[] { 2d, 4d }, new[] { 3d, 5d })
            : new OfficeSeries("Paint", new[] { 2d, 4d }) { ShowMarkers = false };
        using var document = PowerPointDocument.Create();
        var chart = document.AddSlide().AddChart(kind, new OfficeChartData(new[] { "A", "B" }, new[] { series }));
        if (byName) chart.SetSeriesLineColor("Paint", OfficeColor.Parse("FF0000"), OfficeLength.Points(3));
        else chart.SetSeriesLineColor(0, OfficeColor.Parse("FF0000"), OfficeLength.Points(3));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        var properties = markup
            .Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartShapeProperties>().First();
        properties.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.SolidFill>();
        properties.AddChild(new DocumentFormat.OpenXml.Drawing.NoFill(), true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetSnapshot(out var native, out var reason), reason);
        var snapshot = PowerPointChartSnapshotMapper.ToOfficeSnapshot(native, 640, 360,
            new OfficeChartStyle() { SeriesPalette = new[] { OfficeColor.Green } });
        Assert.True(snapshot.Data.Series[0].SeriesStyle!.NoFill);
        Assert.Equal(OfficeColor.Red, snapshot.Data.Series[0].SeriesStyle!.OutlineColor);
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Shapes,
            shape => shape.Shape.StrokeColor == OfficeColor.Red && shape.Shape.StrokeWidth == 3);
    }
}
