using System.Globalization;
using System.Text;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfLargeDocumentLimitTests {
    [Fact]
    public void PagesWithMoreThanAHundredThousandCharactersCanBeDrawn() {
        byte[] pdf = OnePage("BT /F1 2 Tf 0.1 Tc " + string.Concat(Enumerable.Range(0, 260).Select(static line =>
            "1 0 0 1 10 " + (10 + line * 3).ToString(CultureInfo.InvariantCulture) + " Tm (" + string.Concat(Enumerable.Repeat("ab", 200)) + ") Tj\n")) + "ET");
        pdf = PdfDocument.Merge(new[] { PdfDocument.Load(pdf) }).ToBytes();

        Assert.NotEmpty(PdfReadDocument.Open(pdf).Pages[0].ToDrawing().Elements);
        Assert.Throws<OfficeLimitExceededException>(() =>
            PdfReadDocument.Open(pdf, PdfLoadOptions.UntrustedDefaults).Pages[0].ToDrawing());
    }

    [Fact]
    public void APageWithTooManyLinesKeepsItsTextAndReportsTheSkippedBorders() {
        var content = new StringBuilder("0.3 w 0 G\n");
        for (int row = 0; row < 500; row++) {
            for (int column = 0; column < 20; column++)
                content.Append(FormattableString.Invariant($"{10 + column * 25} {10 + row * 1.5} 25 1.5 re S\n"));
        }
        content.Append("BT /F1 10 Tf 1 0 0 1 20 780 Tm (Schedule of parts) Tj ET");

        PdfHtmlConversionResult result = PdfDocument.Load(OnePage(content.ToString())).ToHtmlResult();

        Assert.Contains("Schedule of parts", result.Value, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, static diagnostic => diagnostic.Code == "pdf-table-borders-skipped" &&
            diagnostic.Message.StartsWith("Page 1:", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void APageWhoseBordersNeedTooMuchWorkStillConverts(bool overlappingFills) {
        var content = new StringBuilder("0.3 w 0 G 0.9 g\n");
        if (overlappingFills) {
            // Every border crosses thousands of backgrounds.
            for (int fill = 0; fill < 17_000; fill++) content.Append("10 10 400 400 re f\n");
            foreach (int position in new[] { 100, 200, 300 })
                content.Append(FormattableString.Invariant($"50 {position} m 350 {position} l S {position} 50 m {position} 350 l S\n"));
        } else {
            // Every triangle is compared with each border drawn before it.
            for (int line = 0; line < 5_000; line++)
                content.Append(FormattableString.Invariant($"{10 + line % 50 * 5} {10 + line / 50 * 5} m {14 + line % 50 * 5} {10 + line / 50 * 5} l S\n"));
            for (int triangle = 0; triangle < 2_100; triangle++) content.Append("400 600 m 500 600 l 450 700 l h f\n");
        }
        content.Append("0 g BT /F1 10 Tf 1 0 0 1 20 780 Tm (Schedule of parts) Tj ET");

        PdfHtmlConversionResult result = PdfDocument.Load(OnePage(content.ToString())).ToHtmlResult();

        Assert.Contains("Schedule of parts", result.Value, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, static diagnostic => diagnostic.Code == "pdf-table-borders-skipped");
    }

    [Fact]
    public void TheHtmlOutputLimitGrowsWithThePagesUnlessItIsSet() {
        var unset = new PdfHtmlExportOptions().Clone();
        unset.ScaleDefaultOutputLimit(200);
        Assert.Equal(200_000_000, unset.MaxOutputCharacters);

        var set = new PdfHtmlExportOptions { MaxOutputCharacters = 32_000_000 }.Clone();
        set.ScaleDefaultOutputLimit(200);
        Assert.Equal(32_000_000, set.MaxOutputCharacters);
    }

    private static byte[] OnePage(string content) => Encoding.ASCII.GetBytes(
        "%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
        "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>\nendobj\n" +
        "4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>\nendobj\n" +
        "5 0 obj\n<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n" + content + "\nendstream\nendobj\n" +
        "trailer\n<< /Root 1 0 R /Size 6 >>\n%%EOF");
}
