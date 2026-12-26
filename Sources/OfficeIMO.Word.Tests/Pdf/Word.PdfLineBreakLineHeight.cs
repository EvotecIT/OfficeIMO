using System.Linq;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A line without text is as tall as what stands on it: its own line break, or the paragraph mark after a final
    // break. Text on the lines above doesn't make it taller.
    [Theory]
    [InlineData(20, 72)]
    [InlineData(72, 20)]
    public void SaveAsPdf_LineWithoutTextIsAsTallAsItsBreakOrTheParagraphMark(int secondBreak, int mark) {
        double tallLine = DistanceBelowBreaks(72, 72, 72) - DistanceBelowBreaks(72, null, 72);
        Assert.InRange(tallLine, 36D, 60D);
        Assert.Equal(DistanceBelowBreaks(72, 72, 72) - tallLine * 52D / 72D, DistanceBelowBreaks(72, secondBreak, mark), 1);
    }

    private static double DistanceBelowBreaks(int firstBreak, int? secondBreak, int mark) {
        static string Size(int halfPoints) => "<w:rPr><w:sz w:val=\"" + halfPoints + "\"/></w:rPr>";
        static string Break(int halfPoints) => "<w:r>" + Size(halfPoints) + "<w:br/></w:r>";
        const string spacing = "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/>";
        using WordDocument document = LoadReviewMarkupDocument("<w:p><w:pPr>" + spacing + Size(mark) + "</w:pPr><w:r>" + Size(72) +
            "<w:t>A</w:t></w:r>" + Break(firstBreak) + (secondBreak is int size ? Break(size) : "") + "</w:p><w:p><w:pPr>" + spacing +
            "</w:pPr><w:r><w:t>B</w:t></w:r></w:p>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        double Baseline(string text) => pdf.GetPage(1).Letters.Single(letter => letter.Value == text).StartBaseLine.Y;
        return Baseline("A") - Baseline("B");
    }
}
