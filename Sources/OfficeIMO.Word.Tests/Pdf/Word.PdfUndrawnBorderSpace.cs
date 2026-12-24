using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word draws no line for a "none" border and still keeps its space, once for a run of paragraphs that share it.
    // A "nil" border has no space.
    [Theory]
    [InlineData("none", 10D)]
    [InlineData("nil", 0D)]
    public void SaveAsPdf_UndrawnBorderKeepsItsSpace(string style, double space) {
        double[] plain = UndrawnBorderLines(null), bordered = UndrawnBorderLines(style);
        Assert.Equal(plain[0] - plain[1], bordered[0] - bordered[1], 1);
        Assert.Equal(plain[1] - plain[2] + space, bordered[1] - bordered[2], 1);
    }

    private static double[] UndrawnBorderLines(string? style) {
        using WordDocument document = WordDocument.Create();
        for (int index = 0; index < 3; index++)
            document.AddParagraph("LINE" + index).Edit(p => {
                p.ParagraphProperties = new W.ParagraphProperties();
                if (style != null && index < 2) p.ParagraphProperties.ParagraphBorders = new W.ParagraphBorders(
                    new W.BottomBorder { Val = style == "none" ? W.BorderValues.None : W.BorderValues.Nil, Size = 0, Space = 10, Color = "auto" });
            });
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        return pdf.GetPage(1).GetWords().Select(word => word.Letters[0].StartBaseLine.Y).ToArray();
    }
}
