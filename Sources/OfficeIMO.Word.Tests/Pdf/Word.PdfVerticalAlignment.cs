using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // The page body runs from 72 points to 720 points above the bottom edge; three equal lines share it.
    [Theory]
    [InlineData(OfficeSectionVerticalAlignment.Center)]
    [InlineData(OfficeSectionVerticalAlignment.Bottom)]
    [InlineData(OfficeSectionVerticalAlignment.Justified)]
    public void SaveAsPdf_AlignsEachPageOfASectionBetweenItsMargins(OfficeSectionVerticalAlignment alignment) {
        const string spacing = "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"480\" w:lineRule=\"exact\"/></w:pPr>";
        const string link = "<w:hyperlink w:anchor=\"top\"><w:r><w:t>Second</w:t></w:r></w:hyperlink>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p>" + spacing + "<w:bookmarkStart w:id=\"0\" w:name=\"top\"/><w:r><w:t>First</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>" +
            "<w:p>" + spacing + link + "</w:p><w:p>" + spacing + "<w:r><w:t>Third</w:t></w:r></w:p>" +
            "<w:p>" + spacing.Replace("<w:spacing", "<w:pageBreakBefore/><w:spacing") + "<w:r><w:t>Alone</w:t></w:r></w:p>");
        double[] Baselines(OfficeSectionVerticalAlignment value, out double linkBottom) {
            document.Sections[0].VerticalAlignment = value;
            using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
            using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            Assert.Equal(2, pdf.NumberOfPages);
            linkBottom = Assert.Single(pdf.GetPage(1).GetAnnotations()).Rectangle.Bottom;
            return pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Letters[0].StartBaseLine.Y).ToArray();
        }

        double[] top = Baselines(OfficeSectionVerticalAlignment.Top, out double topLink);
        double[] aligned = Baselines(alignment, out double alignedLink);
        double[] expected = alignment switch {
            // 648 points of page body hold 72 points of text on the first page and 24 on the second.
            OfficeSectionVerticalAlignment.Center => new[] { 288D, 288D, 288D, 312D },
            OfficeSectionVerticalAlignment.Bottom => new[] { 576D, 576D, 576D, 624D },
            _ => new[] { 0D, 288D, 576D, 0D }
        };
        for (int index = 0; index < expected.Length; index++) Assert.Equal(expected[index], top[index] - aligned[index], 1);
        Assert.Equal(expected[1], topLink - alignedLink, 1);
    }

    [Fact]
    public void SaveAsPdf_LeavesAPageWithFootnotesAtItsTopAndAlignsTheOthers() {
        double[] Baselines(OfficeSectionVerticalAlignment alignment) {
            using WordDocument document = LoadReviewMarkupDocument(
                "<w:p><w:r><w:t>Noted</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Alone</w:t></w:r></w:p>");
            document.Paragraphs[0].AddFootnote("Remark");
            document.Sections[0].VerticalAlignment = alignment;
            using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
            using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            return pdf.GetPages().Select(page => page.Letters.First(letter => letter.Value is "N" or "A").StartBaseLine.Y).ToArray();
        }

        double[] top = Baselines(OfficeSectionVerticalAlignment.Top), centered = Baselines(OfficeSectionVerticalAlignment.Center);
        Assert.Equal(top[0], centered[0], 1);
        Assert.InRange(top[1] - centered[1], 280D, 324D);
    }
}
