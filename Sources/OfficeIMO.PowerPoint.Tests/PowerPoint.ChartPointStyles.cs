using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartPointStylesTests {
    [Fact]
    public void PointOutlineJoinSurvivesSemanticHtmlRoundTrip() {
        var outline = new OfficeChartPointStyle(noFill: true, outlineColor: OfficeColor.Black,
            outlineWidth: global::OfficeIMO.OfficeLength.Points(2), outlineJoin: OfficeStrokeLineJoin.Round);
        using PowerPointDocument authored = PowerPointDocument.Create();
        authored.AddSlide().AddChart(OfficeChartType.Pie, Data(OfficeChartType.Pie, new OfficeChartPointStyle?[] { outline, null, null }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(600), Height = global::OfficeIMO.OfficeLength.Points(320) });
        using PowerPointDocument htmlReopened = OfficeIMO.Html.HtmlConversionDocument.Parse(authored.ToHtml())
            .ToPowerPoint();
        Assert.True(htmlReopened.Slides.Single().Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeStrokeLineJoin.Round, snapshot.Data.Series[0].PointStyles![0]!.OutlineJoin);
    }

    [Fact]
    public void PointStyles_ClearCompetingDirectAndMarkerOverrides() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.Line,
            Data(OfficeChartType.Line, new OfficeChartPointStyle?[] { null, null, null }));
        var markup = PowerPointPackageFixture.ReadChartSpace(chart);
        LineChartSeries series = markup.Descendants<LineChartSeries>().Single();
        var point = new DataPoint(new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 0U },
            new Marker(new ChartShapeProperties(new SolidFill(new RgbColorModelHex { Val = "0000FF" }))),
            new ChartShapeProperties(new SolidFill(new RgbColorModelHex { Val = "FF0000" })));
        point.ChartShapeProperties!.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("", "bwMode", "", "black"));
        point.Marker!.ChartShapeProperties!.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("", "bwMode", "", "gray"));
        series.AddChild(point, true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);

        chart.SetDataPointStyle(0, 0, new OfficeChartPointStyle(OfficeColor.FromRgb(0, 128, 0)));
        point = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<DataPoint>().Single();
        Assert.Null(point.ChartShapeProperties?.GetFirstChild<SolidFill>());
        Assert.Equal("008000", point.Marker!.ChartShapeProperties!.GetFirstChild<SolidFill>()!
            .GetFirstChild<RgbColorModelHex>()!.Val!.Value);
        chart.SetDataPointStyle(0, 0, null);
        point = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<DataPoint>().Single();
        Assert.Null(point.ChartShapeProperties?.GetFirstChild<SolidFill>());
        Assert.Null(point.Marker?.ChartShapeProperties?.GetFirstChild<SolidFill>());
        Assert.Equal("black", point.ChartShapeProperties!.GetAttribute("bwMode", "").Value);
        Assert.Equal("gray", point.Marker!.ChartShapeProperties!.GetAttribute("bwMode", "").Value);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void PointStyles_WidthOnlyColumnOutlineMatchesDirectAndReopenedRendering() {
        var data = Data(OfficeChartType.ColumnClustered, new OfficeChartPointStyle?[] {
            new(outlineWidth: global::OfficeIMO.OfficeLength.Points(2)), null, null });
        using PowerPointDocument authored = PowerPointDocument.Create();
        authored.AddSlide().AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(600), Height = global::OfficeIMO.OfficeLength.Points(320) });
        using var bytes = new MemoryStream(authored.ToBytes());
        using PowerPointDocument reopened = PowerPointDocument.Load(bytes);
        Assert.True(reopened.Slides.Single().Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        foreach (OfficeChartData source in new[] { data, snapshot.Data }) {
            OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, source) {
                Name = "Results",
                Width = global::OfficeIMO.OfficeLength.Points(600),
                Height = global::OfficeIMO.OfficeLength.Points(320),
                Layout = new OfficeChartLayout() { ShowLegend = false }
            });
            Assert.Contains(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Rectangle &&
                shape.Shape.StrokeColor == OfficeColor.Black && shape.Shape.StrokeWidth == 2 && shape.Shape.Height > 50);
        }
        Assert.Empty(reopened.ValidateWithSchema());
    }

    public static IEnumerable<object[]> StyledKinds() {
        foreach (OfficeChartType kind in new[] { OfficeChartType.Pie, OfficeChartType.Doughnut,
            OfficeChartType.ColumnClustered, OfficeChartType.Scatter, OfficeChartType.Bubble })
            foreach (OfficeChartHatchPattern hatch in Enum.GetValues(typeof(OfficeChartHatchPattern)))
                yield return new object[] { kind, hatch };
    }

    [Theory]
    [MemberData(nameof(StyledKinds))]
    public void PointStyles_SurviveNativeAuthoringReopenUpdateAndReset(OfficeChartType kind, OfficeChartHatchPattern hatch) {
        var outline = new OfficeChartPointStyle(noFill: true, outlineColor: OfficeColor.Black, outlineWidth: global::OfficeIMO.OfficeLength.Points(2));
        var pattern = new OfficeChartPointStyle(OfficeColor.White, hatch: hatch,
            hatchColor: OfficeColor.Parse("#7300A3"), outlineColor: OfficeColor.Black, outlineWidth: global::OfficeIMO.OfficeLength.Points(1));
        using PowerPointDocument authored = PowerPointDocument.Create();
        authored.AddSlide().AddChart(kind, Data(kind, new[] { null, outline, pattern }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(600), Height = global::OfficeIMO.OfficeLength.Points(320) });
        using var bytes = new MemoryStream(authored.ToBytes());
        using PowerPointDocument reopened = PowerPointDocument.Load(bytes);
        PowerPointChart chart = reopened.Slides.Single().Charts.Single();
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        AssertStyles(snapshot, hatch);
        Assert.Empty(reopened.ValidateWithSchema());
        using (PowerPointDocument htmlReopened = OfficeIMO.Html.HtmlConversionDocument.Parse(reopened.ToHtml()).ToPowerPoint()) {
            Assert.True(htmlReopened.Slides.Single().Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot htmlSnapshot));
            AssertStyles(htmlSnapshot, hatch);
        }
        chart.UpdateData(Data(kind, new[] { null, outline, pattern }));
        Assert.True(chart.TryGetOfficeSnapshot(out snapshot));
        AssertStyles(snapshot, hatch);
        chart.SetDataPointStyle(0, 1, null).SetDataPointStyle(0, 2, null);
        Assert.True(chart.TryGetOfficeSnapshot(out snapshot));
        Assert.Null(snapshot.Data.Series[0].PointStyles);
        Assert.Empty(reopened.ValidateWithSchema());
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Bubble)]
    public void PointStyles_PreserveExplicitOutlineVisibilityWithoutColourOrWidth(OfficeChartType kind) {
        using PowerPointDocument authored = PowerPointDocument.Create();
        authored.AddSlide().AddChart(kind, Data(kind, new OfficeChartPointStyle?[] {
            new(showOutline: true), new(showOutline: false), null }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(600), Height = global::OfficeIMO.OfficeLength.Points(320) });
        using var bytes = new MemoryStream(authored.ToBytes());
        using PowerPointDocument reopened = PowerPointDocument.Load(bytes);
        Assert.True(reopened.Slides.Single().Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.True(snapshot.Data.Series[0].PointStyles![0]!.ShowOutline);
        Assert.False(snapshot.Data.Series[0].PointStyles![1]!.ShowOutline);
        Assert.Empty(reopened.ValidateWithSchema());
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    [InlineData(OfficeChartType.ColumnClustered)]
    public void PointStyles_RenderHatchesInPngHtmlAndPdf(OfficeChartType kind) {
        var hatch = new OfficeChartPointStyle(hatch: OfficeChartHatchPattern.DiagonalCross,
            hatchColor: OfficeColor.Parse("#7300A3"), outlineColor: OfficeColor.Black, outlineWidth: global::OfficeIMO.OfficeLength.Points(2));
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(640),OfficeIMO.OfficeLength.Points(360));
        presentation.AddSlide().AddChart(kind, Data(kind, new[] { null, null, hatch }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(600), Height = global::OfficeIMO.OfficeLength.Points(320) });
        Assert.True(OfficePngReader.TryDecode(presentation.Slides.Single().ToImage().Bytes, out OfficeRasterImage? raster));
        int hatchPixels = 0;
        for (int y = 0; y < raster!.Height; y++)
            for (int x = 0; x < raster.Width; x++)
                if (IsPurpleStroke(raster.GetPixel(x, y))) hatchPixels++;
        Assert.True(hatchPixels > 50, "Hatch strokes should be visible; actual pixels " + hatchPixels);
        string html = presentation.ToHtml(new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview });
        Assert.Contains("clipPath", html, StringComparison.Ordinal);
        Assert.Contains("#7300A3", html, StringComparison.OrdinalIgnoreCase);
        byte[] pdf = presentation.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        var page = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(pdf).Render.Pages(options:
            new OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, MaxOutputs = 1 }));
        Assert.True(OfficePngReader.TryDecode(page.Bytes!, out raster));
        hatchPixels = 0;
        for (int y = 0; y < raster!.Height; y++)
            for (int x = 0; x < raster.Width; x++)
                if (IsPurpleStroke(raster.GetPixel(x, y))) hatchPixels++;
        Assert.True(hatchPixels > 50, "Hatch strokes should be visible in PDF; actual pixels " + hatchPixels);
    }

    private static OfficeChartData Data(OfficeChartType kind, OfficeChartPointStyle?[] styles) {
        OfficeSeries series = kind == OfficeChartType.Bubble
            ? OfficeSeries.CreateBubble("Status", new double[] { 1, 2, 3 }, new double[] { 3, 2, 1 }, new double[] { 3, 2, 1 })
            : new OfficeSeries("Status", new double[] { 3, 2, 1 }) {
                XValues = kind == OfficeChartType.Scatter ? new double[] { 1, 2, 3 } : null
            };
        return new OfficeChartData(new[] { "Pass", "Unknown", "Fail" }, new[] { series with { PointStyles = styles } });
    }

    private static void AssertStyles(OfficeChartSnapshot snapshot, OfficeChartHatchPattern hatch) {
        IReadOnlyList<OfficeChartPointStyle?> styles = snapshot.Data.Series[0].PointStyles!;
        Assert.Null(styles[0]);
        Assert.True(styles[1]!.NoFill);
        Assert.Equal(OfficeColor.Black, styles[1]!.OutlineColor);
        Assert.Equal(2, styles[1]!.OutlineWidth?.ToPoints());
        Assert.Equal(hatch, styles[2]!.Hatch);
        Assert.Equal(OfficeColor.Parse("#7300A3"), styles[2]!.HatchColor);
    }
    // Thin hatch strokes blend with their background during antialiasing.
    private static bool IsPurpleStroke(OfficeColor pixel) =>
        pixel.R < 200 && pixel.G < 150 && pixel.B > pixel.G + 40 && pixel.R > pixel.G + 20;
}
