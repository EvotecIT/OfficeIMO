using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // An empty header paragraph whose indents leave no width still takes its line, and the rest of the header
    // keeps its own layout.
    [Fact]
    public void SaveAsPdf_EmptyHeaderParagraphWithIndentsWiderThanThePageKeepsTheHeaderLayout() {
        double Body(string right) {
            using WordDocument document = WordDocument.Create();
            document.PageSetup.Header.AddParagraph().Edit(p => p.ParagraphProperties = new W.ParagraphProperties(
                new W.SpacingBetweenLines { Before = "0", After = "0", Line = "1600", LineRule = W.LineSpacingRuleValues.Exact },
                new W.Indentation { Left = "0", Right = right }));
            document.AddParagraph("BODY");
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            return Assert.Single(pdf.GetPage(1).GetWords()).Letters[0].StartBaseLine.Y;
        }

        double plain = Body("0");
        Assert.True(plain < 792D - 116D, $"The header line does not push the body down: {plain}.");
        Assert.Equal(plain, Body("11061"), 1);
    }
}
