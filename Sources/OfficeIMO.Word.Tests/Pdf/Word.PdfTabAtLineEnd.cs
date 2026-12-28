using DocumentFormat.OpenXml;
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

    // Text width 468pt, right indent as given. The place of each field as "line:left edge" or "line:-right edge" from the left margin.
    [Theory]
    // A stop past the margin leaves no room for its tab: the text goes below it, in the older layout it stays at the stop.
    [InlineData(15, "left", 480, 0, "ab|cd", "0:0 2:0")]
    [InlineData(14, "left", 480, 0, "ab|cd", "0:0 0:480")]
    [InlineData(14, "right", 504, 0, "ab|cd", "0:0 0:-504")]
    // The last right or center tab of a line keeps its text on the line, up to the margin.
    [InlineData(15, "right", 504, 0, "ab|cd", "0:0 0:-468")]
    [InlineData(15, "right", 504, 0, "ab|cd|ef", "0:0 2:0 2:-468")]
    [InlineData(15, "center", 465, 0, "ab|cd", "0:0 0:-468")]
    [InlineData(14, "center", 465, 0, "ab|cd", "0:0 0:-468")]
    // A stop at the margin has room for its tab but not for text after it.
    [InlineData(15, "left", 468, 0, "ab|cd", "0:0 2:0")]
    [InlineData(15, "left", 468, 0, "ab|\ncd", "0:0 1:0")]
    // In the older layout tabs at the end of a full line add no line.
    [InlineData(14, "right", 468, 0, "ab|cd||\nef", "0:0 0:-468 1:0")]
    // A stop in the right indent is still on the line.
    [InlineData(15, "left", 440, 40, "ab|cd", "0:0 0:440")]
    public void SaveAsPdf_TabStopPastTheMarginFollowsTheLayoutOfTheDocument(int mode, string alignment, int stop, int rightIndent, string fields, string expected) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = mode == 15 ? WordCompatibilityMode.Word2013 : WordCompatibilityMode.Word2010;
        document.PageSetup.Margins.Left = document.PageSetup.Margins.Right = OfficeIMO.OfficeLength.Points(72);
        document.PageSetup.Size.Width = OfficeIMO.OfficeLength.Points(612);
        document.AddParagraph("").Edit(p => {
            p.ParagraphProperties = new W.ParagraphProperties(
                new W.Tabs(new W.TabStop { Val = new W.TabStopValues(alignment), Position = stop * 20 }),
                new W.SpacingBetweenLines { Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Exact },
                new W.Indentation { Right = (rightIndent * 20).ToString(System.Globalization.CultureInfo.InvariantCulture) });
            foreach (string part in System.Text.RegularExpressions.Regex.Split(fields, @"([|\n])").Where(part => part.Length > 0))
                p.Append(new W.Run(part == "|" ? new W.TabChar() : part == "\n" ? new W.Break() : (OpenXmlElement)new W.Text(part)));
        });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters);
        double top = words["ab"][0].StartBaseLine.Y;
        string[] places = expected.Split(' ');
        string[] texts = fields.Split('|', '\n').Where(text => text.Length > 0).ToArray();
        for (int index = 0; index < texts.Length; index++) {
            var letters = words[texts[index]];
            double x = double.Parse(places[index].Split(':')[1], System.Globalization.CultureInfo.InvariantCulture);
            Assert.Equal(int.Parse(places[index].Split(':')[0], System.Globalization.CultureInfo.InvariantCulture), (top - letters[0].StartBaseLine.Y) / 12D, 1);
            Assert.InRange((places[index].Contains('-') ? -letters[letters.Count - 1].EndBaseLine.X + 72 : letters[0].StartBaseLine.X - 72) - x, -0.6, 0.6);
        }
    }

    // A right stop in the page margin is reached in a footer as it is in the text.
    [Fact]
    public void SaveAsPdf_TabStopInTheMarginIsReachedInAFooter() {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
        document.PageSetup.Margins.Left = document.PageSetup.Margins.Right = OfficeIMO.OfficeLength.Points(72);
        document.PageSetup.Size.Width = OfficeIMO.OfficeLength.Points(612);
        foreach (WordParagraph paragraph in new[] { document.AddParagraph(""), document.PageSetup.Footer.AddParagraph("") }) paragraph.Edit(p => {
            p.ParagraphProperties = new W.ParagraphProperties(new W.Tabs(new W.TabStop { Val = W.TabStopValues.Right, Position = 504 * 20 }));
            p.Append(new W.Run(new W.Text("ab"), new W.TabChar(), new W.Text("cd")));
        });
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(new[] { 576D, 576D }, pdf.GetPage(1).Letters.Where(letter => letter.Value == "d").Select(letter => Math.Round(letter.EndBaseLine.X, 1)));
    }

    // The export can set narrower margins than the document has. Text before a right stop past the edge of the page ends at the edge then.
    [Fact]
    public void SaveAsPdf_TabStopInTheMarginKeepsTheTextOnThePage() {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
        document.PageSetup.Margins.Left = document.PageSetup.Margins.Right = OfficeIMO.OfficeLength.Points(72);
        document.PageSetup.Size.Width = OfficeIMO.OfficeLength.Points(612);
        document.AddParagraph("").Edit(p => {
            p.ParagraphProperties = new W.ParagraphProperties(new W.Tabs(new W.TabStop { Val = W.TabStopValues.Right, Position = 576 * 20 }));
            p.Append(new W.Run(new W.Text("ab"), new W.TabChar(), new W.Text("cd")));
        });
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false,
            Margins = new OfficeIMO.OfficeInsets(OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(0), OfficeIMO.OfficeLength.Points(72)) })
            .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value != " ").ToList();
        Assert.Equal("abcd", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => Assert.InRange(letter.EndBaseLine.X, 0D, 612D));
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
