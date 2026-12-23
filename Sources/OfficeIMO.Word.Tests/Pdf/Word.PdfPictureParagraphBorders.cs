using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Neighbouring paragraphs with the same top border share one rule, also when the second holds only a picture.
    [Fact]
    public void SaveAsPdf_PictureParagraphSharesTheRuleOfThePreviousParagraph() {
        using WordDocument document = WordDocument.Create();
        WordParagraph text = document.AddParagraph("TEXT"), logo = document.AddParagraph();
        using var png = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeIMO.OfficeColor.Red), OfficeImageExportFormat.Png));
        logo.AddImage(png, OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(40), new OfficeIMO.Word.WordImageOptions { FileName = "logo.png" });
        foreach (WordParagraph paragraph in new[] { text, logo })
            paragraph.Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphBorders(
                new W.TopBorder { Val = W.BorderValues.Single, Size = 8, Space = 1, Color = "333333" })));

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var page = pdf.GetPage(1);
        var rule = Assert.Single(page.Paths).GetBoundingRectangle()!.Value;
        Assert.True(rule.Bottom > page.GetWords().Single().BoundingBox.Top);
    }
}
