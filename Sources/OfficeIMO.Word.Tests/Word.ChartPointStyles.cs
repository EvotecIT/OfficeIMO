using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartPointStylesTests {
    [Fact]
    public void PointStyles_RejectConflictingDirectAndMarkerShapeOwners() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Line,            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Measured", new[] { 2d, 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            C.LineChartSeries native = space.Descendants<C.LineChartSeries>().Single();
            var point = new C.DataPoint(new C.Index { Val = 0 });
            point.AddChild(new C.Marker(new C.ChartShapeProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = "0000FF" }))), true);
            point.AddChild(new C.ChartShapeProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })), true);
            native.AddChild(point, true);
        });
        Assert.False(chart.TryGetSnapshot(out _));
    }

    [Fact]
    public void PointStyles_RejectDuplicateNativeMarkersOnOnePoint() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Line,            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Measured", new[] { 2d, 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            C.LineChartSeries native = space.Descendants<C.LineChartSeries>().Single();
            var point = new C.DataPoint(new C.Index { Val = 0 });
            point.Append(new C.Marker(new C.ChartShapeProperties()), new C.Marker(new C.ChartShapeProperties()));
            native.AddChild(point, true);
        });

        Assert.False(chart.TryGetSnapshot(out _));
    }

    [Fact]
    public void PointStyles_RejectUnprojectedNativeShapeAttributes() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Pie, Status(("Pass", 3d), ("Fail", 1d)), StatusOptions());
        chart.SetDataPointStyle(0, 0, new(OfficeColor.White));
        WordChartXml.Edit(document, chart, space => space
            .Descendants<C.DataPoint>().Single().ChartShapeProperties!
            .SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("", "bwMode", "", "black")));
        Assert.False(chart.TryGetSnapshot(out _));
    }

    [Fact]
    public void PointStyles_PreserveNativePieAppearanceAndPdfAfterReopen() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try {
            using (WordDocument authored = WordDocument.Create(path)) {
                WordChart authoredChart = authored.AddChart(OfficeChartType.Pie, Status(("Pass", 3d), ("Unknown", 2d), ("Fail", 1d)), StatusOptions());
                authoredChart.SetDataPointStyle(0, 0, new(showOutline: true));
                authoredChart.SetDataPointStyle(0, 1, new(noFill: true, outlineColor: OfficeColor.Black, outlineWidth: global::OfficeIMO.OfficeLength.Points(2),
                    outlineJoin: OfficeStrokeLineJoin.Round));
                authoredChart.SetDataPointStyle(0, 2, new(OfficeColor.White, hatch: OfficeChartHatchPattern.WideForwardDiagonal,
                    hatchColor: OfficeColor.Parse("#7300A3"), outlineColor: OfficeColor.Black));
                authored.Save();
            }
            using WordDocument reopened = WordDocument.Load(path);
            WordChart chart = Assert.Single(reopened.Charts);
            Assert.True(chart.TryGetSnapshot(out WordChartInfo snapshot));
            Assert.True(snapshot.Data.Series[0].PointStyles![0]!.ShowOutline);
            Assert.True(snapshot.Data.Series[0].PointStyles![1]!.NoFill);
            Assert.Equal(OfficeStrokeLineJoin.Round, snapshot.Data.Series[0].PointStyles![1]!.OutlineJoin);
            Assert.Equal(OfficeChartHatchPattern.WideForwardDiagonal, snapshot.Data.Series[0].PointStyles![2]!.Hatch);
            Assert.Empty(reopened.ValidateDocument());
            var options = new WordPdfExportOptions { IncludePageNumbers = false };
            byte[] pdf = reopened.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
            Assert.DoesNotContain(options.Warnings, warning => warning.Code == "unsupported-chart");
            var page = Assert.Single(PdfCore.PdfDocument.Load(pdf).Render.Pages(options:
                new PdfCore.PdfImageExportOptions { Scale = 72 / 96D, MaxOutputs = 1 }));
            Assert.True(OfficePngReader.TryDecode(page.Bytes!, out OfficeRasterImage? raster));
            int pixels = 0;
            for (int y = 0; y < raster!.Height; y++)
                for (int x = 0; x < raster.Width; x++)
                    if (IsPurpleStroke(raster.GetPixel(x, y))) pixels++;
            Assert.True(pixels > 25, "Expected hatch strokes in the PDF; actual pixels " + pixels);
            chart.SetDataPointStyle(0, 0, null).SetDataPointStyle(0, 1, null).SetDataPointStyle(0, 2, null);
            Assert.True(chart.TryGetSnapshot(out snapshot));
            Assert.Null(snapshot.Data.Series[0].PointStyles);
        } finally { if (File.Exists(path)) File.Delete(path); }
    }
    private static OfficeChartData Status(params (string Name, double Value)[] slices) =>
        new(slices.Select(slice => slice.Name).ToArray(), new[] { new OfficeSeries("Status", slices.Select(slice => slice.Value).ToArray()) });

    private static WordChartOptions StatusOptions() =>
        new() { Title = "Status", Width = OfficeIMO.OfficeLength.Pixels(360), Height = OfficeIMO.OfficeLength.Pixels(180) };

    // Thin hatch strokes blend with their background during antialiasing.
    private static bool IsPurpleStroke(OfficeColor pixel) =>
        pixel.R < 200 && pixel.G < 150 && pixel.B > pixel.G + 40 && pixel.R > pixel.G + 20;
}
