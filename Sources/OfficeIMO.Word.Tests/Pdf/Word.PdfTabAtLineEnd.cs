using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A tab reached at the end of a full line goes to the next line, so a paragraph of tabs can be two lines high.
    [Theory]
    [InlineData(2, 15, 1)]
    [InlineData(3, 15, 2)]
    // Before Word 2013 the stop past the margin keeps the tab on its line.
    [InlineData(3, 14, 1)]
    public void SaveAsPdf_TabAtTheEndOfALineStartsTheNextLine(int tabs, int mode, int lines) {
        Assert.Equal(lines * TabbedParagraphGap(0) - (lines - 1) * TabbedParagraphGap(-1), TabbedParagraphGap(tabs, mode), 1);
    }

    // The distance between the lines around a paragraph of tabs; without the paragraph for a negative count.
    private static double TabbedParagraphGap(int tabs, int mode = 15) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = mode == 15 ? WordCompatibilityMode.Word2013 : WordCompatibilityMode.Word2010;
        document.PageSetup.Margins.Left = document.PageSetup.Margins.Right = OfficeIMO.OfficeLength.Points(72);
        document.PageSetup.Size.Width = OfficeIMO.OfficeLength.Points(612);
        for (int index = 0; index < 3; index++) {
            if (index == 1 && tabs < 0) continue;
            document.AddParagraph(index == 1 ? "" : "LINE" + index).Edit(p => {
                p.ParagraphProperties = new W.ParagraphProperties(
                    new W.Tabs(new W.TabStop { Val = W.TabStopValues.Center, Position = 4680 }, new W.TabStop { Val = W.TabStopValues.Right, Position = 9360 },
                        new W.TabStop { Val = W.TabStopValues.Right, Position = 10490 }),
                    new W.SpacingBetweenLines { Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto });
                if (index == 1 && tabs > 0) p.Append(new W.Run(Enumerable.Range(0, tabs).Select(_ => new W.TabChar())));
            });
        }
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        return words["LINE0"] - words["LINE2"];
    }
}
