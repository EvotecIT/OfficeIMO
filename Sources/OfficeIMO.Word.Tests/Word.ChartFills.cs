using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Compares the fills of charts with the Word export described in Documents/Charts/Fills/PROVENANCE.md.</summary>
public sealed class WordChartFillsTests {
    private static string Fixture => Path.Combine(AppContext.BaseDirectory, "Documents", "Charts", "Fills", "fills.docx");

    [Fact]
    public void OnlyRectanglesAroundACornerOfTheChartAreaAreReported() {
        using var document = WordDocument.Load(Fixture);

        int[] reported = Enumerable.Range(0, document.Charts.Count)
            .Where(index => Render(document.Charts[index]).Diagnostics.Any(diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart))
            .Select(index => index + 1).ToArray();

        Assert.Equal(new[] { 30, 33 }, reported);
    }

    [Theory]
    [InlineData(7)] // circles
    [InlineData(8)] // rectangles
    public void GradientsAroundACornerHaveTheColorsOfWord(int number) {
        using var document = WordDocument.Load(Fixture);
        Assert.True(OfficePngReader.TryDecode(Render(document.Charts[number - 1]).Bytes, out OfficeRasterImage? image));
        // The last bar is the last run of colored pixels in the middle row of the plot area and reaches from there up and down.
        int row = image!.Height / 2, right = image.Width - 1, left, top = row, bottom = row;
        while (!IsColored(image.GetPixel(right, row))) right--;
        for (left = right; IsColored(image.GetPixel(left - 1, row));) left--;
        int middle = (left + right) / 2;
        while (IsColored(image.GetPixel(middle, top - 1))) top--;
        while (IsColored(image.GetPixel(middle, bottom + 1))) bottom++;

        AssertNear(235, 125, 68, image.GetPixel(middle, (top + bottom) / 2));
        AssertNear(127, 78, 57, image.GetPixel(middle, top + (int)((bottom - top) * 0.15D)));
    }

    private static bool IsColored(OfficeColor color) => Math.Max(color.R, Math.Max(color.G, color.B)) - Math.Min(color.R, Math.Min(color.G, color.B)) > 12;

    private static void AssertNear(int red, int green, int blue, OfficeColor actual) =>
        Assert.True(Math.Abs(red - actual.R) <= 12 && Math.Abs(green - actual.G) <= 12 && Math.Abs(blue - actual.B) <= 12, $"Expected {red},{green},{blue} but found {actual}.");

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
