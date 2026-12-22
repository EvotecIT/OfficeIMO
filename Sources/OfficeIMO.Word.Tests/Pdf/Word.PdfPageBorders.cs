using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Borders are 3 points wide. The page measures its 24 points to their outside, text its 4 points to their inside.
    [Theory]
    [InlineData("page", 24, "allPages", 24D, 588D, 24D, 768D, true, true)]
    [InlineData("page", 24, "firstPage", 24D, 588D, 24D, 768D, true, false)]
    [InlineData("text", 4, "notFirstPage", 65D, 547D, 65D, 727D, false, true)]
    public void SaveAsPdf_DrawsPageBordersAtTheirDistanceOnTheirPages(string offsetFrom, int space, string display,
        double left, double right, double bottom, double top, bool first, bool second) {
        string Side(string name) => "<w:" + name + " w:val=\"single\" w:sz=\"24\" w:space=\"" + space + "\" w:color=\"FF0000\"/>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Two</w:t></w:r></w:p>",
            sectionXml: "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" +
                "<w:pgBorders w:offsetFrom=\"" + offsetFrom + "\" w:display=\"" + display + "\">" + Side("top") + Side("left") + Side("bottom") + Side("right") + "</w:pgBorders>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out OfficeConversionReport report);
        Assert.DoesNotContain(report.Diagnostics, item => item.Code is "content-omitted" or "content-approximated");
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        bool[] drawn = pdf.GetPages().Select(page => {
            var lines = page.Paths.Select(path => path.GetBoundingRectangle()).Where(bounds => bounds.HasValue).Select(bounds => bounds!.Value).ToList();
            if (lines.Count == 0) return false;
            // Path bounds run along the middle of a line, so the outside is half its width further out.
            var vertical = lines.Where(line => line.Width < 1D).ToList();
            var horizontal = lines.Where(line => line.Height < 1D).ToList();
            Assert.Equal(left, vertical.Min(line => line.Left) - 1.5D, 1);
            Assert.Equal(right, vertical.Max(line => line.Right) + 1.5D, 1);
            Assert.Equal(bottom, horizontal.Min(line => line.Bottom) - 1.5D, 1);
            Assert.Equal(top, horizontal.Max(line => line.Top) + 1.5D, 1);
            return true;
        }).ToArray();
        Assert.Equal(new[] { first, second }, drawn);
    }
}
