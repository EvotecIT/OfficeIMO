using System.Linq;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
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

    // A picture after the final break stands on the line of the paragraph mark, and a hidden one leaves nothing on it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_PictureAfterTheFinalBreakLeavesItsLineTheHeightOfTheParagraphMark(bool hidden) {
        Assert.Equal(Distance(picture: false), Distance(picture: true), 1);

        double Distance(bool picture) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            if (picture) {
                using var image = new System.IO.MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(4, 4));
                paragraph.AddImage(image, OfficeLength.Points(20D), OfficeLength.Points(6D), new WordImageOptions { FileName = "picture.png" });
            }
            paragraph.Edit(p => {
                W.ParagraphProperties properties = p.ParagraphProperties ??= new W.ParagraphProperties();
                properties.SpacingBetweenLines = new W.SpacingBetweenLines { Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto };
                properties.ParagraphMarkRunProperties = new W.ParagraphMarkRunProperties(new W.FontSize { Val = "22" });
                if (hidden) foreach (W.Run run in p.Elements<W.Run>()) run.RunProperties = new W.RunProperties(new W.Vanish());
                p.InsertAfter(new W.Run(new W.RunProperties(new W.FontSize { Val = "96" }), new W.Text("A"), new W.Break()), properties);
            });
            document.AddParagraph("B");
            using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            double Baseline(string text) => pdf.GetPage(1).Letters.Single(letter => letter.Value == text).StartBaseLine.Y;
            return Baseline("A") - Baseline("B");
        }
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
