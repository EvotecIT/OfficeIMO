using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // The empty paragraph takes no line when the character style of its mark hides it.
    [Fact]
    public void SaveAsPdf_EmptyParagraphWithAMarkHiddenByItsCharacterStyleTakesNoLine() {
        Assert.Equal(HiddenMarkGap("<w:rPr><w:vanish/></w:rPr>"), HiddenMarkGap("<w:rPr><w:rStyle w:val=\"HiddenMark\"/></w:rPr>"), 2);
        Assert.True(HiddenMarkGap("") - HiddenMarkGap("<w:rPr><w:rStyle w:val=\"HiddenMark\"/></w:rPr>") > 5D);
    }

    private static double HiddenMarkGap(string markProperties) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t>First</w:t></w:r></w:p><w:p><w:pPr>" + markProperties + "</w:pPr></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>");
        WordPartXml.EditStyles(document, styles => styles.Append(new DocumentFormat.OpenXml.Wordprocessing.Style(
            new DocumentFormat.OpenXml.Wordprocessing.StyleName { Val = "HiddenMark" },
            new DocumentFormat.OpenXml.Wordprocessing.StyleRunProperties(new DocumentFormat.OpenXml.Wordprocessing.Vanish())) {
            Type = DocumentFormat.OpenXml.Wordprocessing.StyleValues.Character, StyleId = "HiddenMark", CustomStyle = true
        }));
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().ToArray();
        return words[0].Letters[0].StartBaseLine.Y - words[1].Letters[0].StartBaseLine.Y;
    }
}
