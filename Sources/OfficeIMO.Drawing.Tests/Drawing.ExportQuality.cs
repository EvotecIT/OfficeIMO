using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingExportQualityTests {
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Radar)]
    public void OverlayTitleRendersAboveThePlot(OfficeChartType kind) {
        var snapshot = new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Values", new[] { 1d, 2d, 3d })
            })) {
            Name = "Native chart",
            Title = "Overlay title",
            Width = global::OfficeIMO.OfficeLength.Points(360),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Style = new OfficeChartStyle() {
                TitleFontSize = OfficeLength.Points(24),
                PlotAreaBackgroundColor = OfficeColor.Parse("#224466")
            },
            Layout = new OfficeChartLayout() { ShowLegend = false, OverlayTitle = true }
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
        OfficeDrawingText title = Assert.IsType<OfficeDrawingText>(drawing.Elements.Last());
        Assert.Equal("Overlay title", title.Text);
    }

    [Fact]
    public void ImportedLargeChartTitleReservesItsFullTextHeight() {
        var snapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1" }, new[] { new OfficeSeries("Volume", new[] { 100d }) })) {
            Name = "Native chart",
            Title = "Shared combination",
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(300),
            Style = new OfficeChartStyle() { TitleFontSize = OfficeLength.Points(24) },
            Layout = new OfficeChartLayout() { ShowLegend = false }
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
        OfficeDrawingText title = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "Shared combination");
        Assert.Equal(24, title.Font.Size);
        Assert.True(title.Height >= 30D);
    }

    [Fact]
    public void SmallAuthoredChartPreservesAbsoluteTitleFontSize() {
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) {
                ShowMarkers = true,
                MarkerSize = OfficeLength.Inches(0.125) + OfficeLength.Points(0.5),
                MarkerShape = OfficeChartMarkerShape.Circle,
                StrokeWidth = global::OfficeIMO.OfficeLength.Points(2)
            } })) {
            Name = "Small chart",
            Title = "Title",
            Width = global::OfficeIMO.OfficeLength.Points(90),
            Height = global::OfficeIMO.OfficeLength.Points(30),
            Style = new OfficeChartStyle() { TitleFontSize = OfficeLength.Points(12) },
            Layout = new OfficeChartLayout() { ShowLegend = false }
        };
        var drawing = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        var title = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "Title");
        Assert.Equal(12, title.Font.Size);
        Assert.Contains(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Ellipse && shape.Shape.Width == 9.5);
        Assert.Contains(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Line && shape.Shape.StrokeWidth == 2);
    }
    [Fact]
    public void QualityAnalysisIncludesTransformedGroupTextAndOverflow() {
        var child = new OfficeDrawing(100, 100);
        child.AddText("Nested", 10, 10, 40, 20);
        child.AddShapeForClippedRendering(OfficeShape.Rectangle(30, 10), 90, 10);
        var drawing = new OfficeDrawing(50, 50);
        drawing.AddEffectDrawing(child, OfficeTransform.Scale(.5, .5));
        drawing.AddText("Outer", 5, 5, 20, 10);
        var issues = OfficeDrawingQualityAnalyzer.Analyze(drawing).Issues;
        Assert.Contains(issues, issue => issue.Kind == OfficeDrawingQualityIssueKind.TextOverlap && issue.ElementIndex == 0 && issue.RelatedElementIndex == 1);
        Assert.Contains(issues, issue => issue.Kind == OfficeDrawingQualityIssueKind.ElementOutsideBounds && issue.ElementIndex == 0);
    }

    [Fact]
    public void SmallChartQualityRenderingStillReportsOverlappingPointLabels() {
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 2d, 2d }) { XValues = new[] { 1d, 1d } } })) {
            Name = "Small scatter",
            Width = global::OfficeIMO.OfficeLength.Points(90),
            Height = global::OfficeIMO.OfficeLength.Points(30),
            Layout = new OfficeChartLayout() { ShowDataLabels = true, ShowDataLabelValues = true }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        Assert.Contains(OfficeDrawingQualityAnalyzer.Analyze(drawing).Issues, issue => issue.Kind == OfficeDrawingQualityIssueKind.TextOverlap);
    }

    [Fact]
    public void ChartQualityRenderingCanPreserveSmallAuthoredDimensions() {
        var snapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) })) {
            Name = "Small chart",
            Width = global::OfficeIMO.OfficeLength.Points(90),
            Height = global::OfficeIMO.OfficeLength.Points(30)
        };
        OfficeDrawing authored = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        Assert.Equal(90d, authored.Width);
        Assert.Equal(30d, authored.Height);
        OfficeDrawing defaultCanvas = OfficeChartDrawingRenderer.Render(snapshot);
        Assert.Equal(240d, defaultCanvas.Width);
        Assert.Equal(150d, defaultCanvas.Height);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Tiff)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public void DrawingRasterExportHonorsTheEncodedByteLimit(OfficeImageExportFormat format) {
        var drawing = new OfficeDrawing(24, 16);
        var error = Assert.Throws<OfficeLimitExceededException>(() => drawing.ToImage(new OfficeImageExportOptions { Format = format, MaxOutputBytes = 1 }));
        Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), error.LimitName);
        var expected = drawing.ToImage(new OfficeImageExportOptions { Format = format });
        var exact = drawing.ToImage(new OfficeImageExportOptions { Format = format, MaxOutputBytes = expected.Bytes.LongLength });
        Assert.Equal(expected.Bytes, exact.Bytes);
    }

    [Theory]
    [InlineData(255)]
    [InlineData(128)]
    [InlineData(0)]
    public void SvgExportPaintsTheSelectedBackgroundBelowExistingContent(int alpha) {
        var drawing = new OfficeDrawing(24, 16);
        var foreground = OfficeShape.Rectangle(8, 8); foreground.FillColor = OfficeColor.Blue; foreground.StrokeWidth = 0;
        drawing.AddShape(foreground, 8, 4);
        var originalShape = drawing.Shapes.Single().Shape;
        var background = new OfficeColor(230, 120, 40, (byte)alpha);
        var options = new OfficeImageExportOptions { BackgroundColor = background };
        var result = drawing.ToImage(options.WithFormat(OfficeImageExportFormat.Svg));
        Assert.True(OfficeSvgDrawingReader.TryRead(result.Bytes, out var imported));
        var raster = OfficeDrawingRasterRenderer.Render(imported!, new OfficeDrawingRasterRenderOptions { Background = OfficeColor.Transparent });
        Assert.Equal(alpha == 0 ? OfficeColor.Transparent : background, raster.GetPixel(2, 2));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(12, 8));
        Assert.Single(drawing.Elements); Assert.Same(originalShape, drawing.Shapes.Single().Shape);
    }

    [Fact]
    public void DefaultSvgBackgroundIsWhiteAndExplicitPageFillStillWins() {
        var drawing = new OfficeDrawing(24, 16);
        var empty = drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.True(OfficeSvgDrawingReader.TryRead(empty.Bytes, out var imported));
        Assert.Equal(OfficeColor.White, OfficeDrawingRasterRenderer.Render(imported!,
            new OfficeDrawingRasterRenderOptions { Background = OfficeColor.Transparent }).GetPixel(2, 2));
        var page = OfficeShape.Rectangle(24, 16); page.FillColor = OfficeColor.Green; page.StrokeWidth = 0;
        drawing.AddShape(page, 0, 0);
        var filled = drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg, BackgroundColor = OfficeColor.Red });
        Assert.True(OfficeSvgDrawingReader.TryRead(filled.Bytes, out imported));
        Assert.Equal(OfficeColor.Green, OfficeDrawingRasterRenderer.Render(imported!,
            new OfficeDrawingRasterRenderOptions { Background = OfficeColor.Transparent }).GetPixel(2, 2));
    }

    private sealed class PointOptions : OfficeImageExportOptions {
        protected override double LogicalUnitsPerInch => 72;
        protected override OfficeOutputOptions CloneCore() => CopyImageExportOptionsTo(new PointOptions());
    }

    [Theory]
    [InlineData(OfficeImageExportQuality.Preview, 96)]
    [InlineData(OfficeImageExportQuality.Screen, 192)]
    [InlineData(OfficeImageExportQuality.Print, 300)]
    public void DensityIsRenderedAndEncodedWithoutMutatingOptions(OfficeImageExportQuality quality, int dpi) {
        var drawing = new OfficeDrawing(72, 36);
        drawing.AddText("Quality", 2, 2, 68, 30, new OfficeFontInfo("Arial", 12), OfficeColor.Black);
        var options = new PointOptions().Quality(quality);
        var image = drawing.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
        Assert.Equal(dpi, image.Width); Assert.Equal(dpi / 2, image.Height);
        // PNG stores integer pixels per metre, with up to 0.0127 DPI rounding.
        Assert.InRange(image.DpiX, dpi - .013, dpi + .013);
        Assert.InRange(image.PhysicalWidth.ToInches(), .999, 1.001);
        Assert.Equal(dpi / 96D, options.Scale);
        Assert.NotEmpty(image.Bytes);
    }

    [Fact]
    public void VectorExportRetainsTextAndPixelLimitsFailExplicitly() {
        var drawing = new OfficeDrawing(72, 36);
        drawing.AddText("Vector label", 0, 0, 72, 30, new OfficeFontInfo("Arial", 10), OfficeColor.Black);
        var options = new PointOptions().Quality(OfficeImageExportQuality.Print);
        var svg = drawing.ToImage(options.WithFormat(OfficeImageExportFormat.Svg));
        Assert.Contains("Vector label", System.Text.Encoding.UTF8.GetString(svg.Bytes));
        options.MaxRasterPixels = 100; options.RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw;
        Assert.Throws<OfficeLimitExceededException>(() => drawing.ToImage(options.WithFormat(OfficeImageExportFormat.Png)));
        using var cancel = new CancellationTokenSource(); cancel.Cancel();
        Assert.Throws<OperationCanceledException>(() => drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg }, cancel.Token));
    }
}
