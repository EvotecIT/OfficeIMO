using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Compares the fills of charts with the Word export described in Documents/Charts/Fills/PROVENANCE.md.</summary>
public sealed class WordChartFillsTests {
    private static string Fixture => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "Fills", "fills.docx");

    [Fact]
    public void OnlyARectangleAroundTheCornerOfTheChartAreaIsReported() {
        using var document = WordDocument.Load(Fixture);

        int[] reported = Enumerable.Range(0, document.Charts.Count)
            .Where(index => Render(document.Charts[index]).Diagnostics.Any(diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart))
            .Select(index => index + 1).ToArray();

        Assert.Equal(new[] { 30 }, reported);
    }

    [Fact]
    public void AnUnreadablePictureIsReported() {
        using var stream = new MemoryStream();
        using (FileStream source = File.OpenRead(Fixture)) source.CopyTo(stream);
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            package.GetEntry("word/media/image1.png")!.Delete();
            using Stream image = package.CreateEntry("word/media/image1.png").Open();
            image.Write(Encoding.ASCII.GetBytes("not a picture"), 0, 13);
        }
        stream.Position = 0;
        using var document = WordDocument.Load(stream);

        Assert.Contains(Render(document.Charts[20]).Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    private static OfficeImageExportResult Render(WordChart chart) =>
        chart.ToImage(new OfficeChartImageExportOptions { ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort } });
}
