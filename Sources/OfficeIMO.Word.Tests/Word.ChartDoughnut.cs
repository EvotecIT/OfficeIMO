using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordChartDoughnutTests {
    [Fact]
    public void Doughnut_SurvivesSaveReopenAndPointStyling() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try {
            using (WordDocument document = WordDocument.Create(path)) {
                WordChart chart = document.AddChart(OfficeChartType.Doughnut,
                    new OfficeChartData(new[] { "Pass", "Unknown", "Fail" }, new[] { new OfficeSeries("Status", new double[] { 8, 2, 1 }) }),
                    new OfficeChartOptions { Title = "Status", Width = OfficeIMO.OfficeLength.Pixels(360), Height = OfficeIMO.OfficeLength.Pixels(180) });
                chart.SetDataPointStyle(0, 0, new(fillColor: OfficeColor.Parse("#168A56")));
                chart.SetDataPointStyle(0, 1, new(noFill: true, outlineColor: OfficeColor.Black, outlineWidth: global::OfficeIMO.OfficeLength.Points(2)));
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(path)) {
                WordChart chart = Assert.Single(document.Charts);
                Assert.True(chart.TryGetSnapshot(out WordChartInfo snapshot));
                Assert.Equal(WordChartSnapshotKind.Doughnut, snapshot.ChartKind);
                Assert.Equal(new[] { "Pass", "Unknown", "Fail" }, snapshot.Data.Categories);
                Assert.Equal(new double[] { 8, 2, 1 }, snapshot.Data.Series[0].Values);
                Assert.True(snapshot.Data.Series[0].PointStyles![1]!.NoFill);
                Assert.Empty(document.ValidateDocument());
                var options = new WordPdfExportOptions { IncludePageNumbers = false };
                byte[] pdf = document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
                var page = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(pdf).Render.Pages(options:
                    new OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, MaxOutputs = 1 }));
                Assert.True(OfficePngReader.TryDecode(page.Bytes!, out OfficeRasterImage? raster));
                int greenPixels = 0;
                for (int y = 0; y < raster!.Height; y++)
                    for (int x = 0; x < raster.Width; x++)
                        if (raster.GetPixel(x, y).Equals(OfficeColor.Parse("#168A56"))) greenPixels++;
                Assert.True(greenPixels > 100, "Expected the native doughnut slice in rendered PDF.");
                Assert.DoesNotContain(options.Warnings, warning => warning.Code == "unsupported-chart");
                document.Save();
            }
            using WordDocument final = WordDocument.Load(path);
            Assert.True(final.Charts.Single().TryGetSnapshot(out WordChartInfo persisted));
            Assert.Equal(new double[] { 8, 2, 1 }, persisted.Data.Series[0].Values);
            Assert.Empty(final.ValidateDocument());
        } finally { if (File.Exists(path)) File.Delete(path); }
    }
}
