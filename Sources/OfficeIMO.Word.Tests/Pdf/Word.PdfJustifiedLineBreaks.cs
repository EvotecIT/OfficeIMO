using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Expected line ends follow Microsoft Word 16 PDF exports. Every character is 6 pt wide and a space can shrink by 1.5 pt.
public partial class Word {
    private const string MonospacedDefaults = "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\"/><w:sz w:val=\"20\"/></w:rPr></w:rPrDefault>" +
        "<w:pPrDefault><w:pPr><w:spacing w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>";

    [Theory]
    // The part before the hyphen fits when the spaces give up 2 of their 7.5 pt.
    [InlineData(178, "aaaa bbbb cccc dddd eeee abcd-efghijkl mnop", "abcd-")]
    [InlineData(178, "aaaa bbbb cccc dddd eeee ab|cd|-|efghijkl mnop", "abcd-")]
    // The spaces cannot shrink by the 17 pt that the last space and the word need.
    [InlineData(103, "a b c d e f g h i be jk lm", "i")]
    // A word longer than a line starts on a line of its own, also when its formatting changes.
    [InlineData(178, "aaaa bbbb cccccccccc|ddddddddddddddddddddddddd eeee", "bbbb")]
    public void SaveAsPdf_JustifiedLineEndsAtTheWordOrHyphenItsSpacesCanReach(int width, string text, string lastWord) {
        using PdfPigDocument pdf = RenderTextFlow(JustifiedParagraph(text, 9026 - width * 20), MonospacedDefaults);
        Assert.Equal(lastWord, FirstLineWords(pdf).Last().Text);
    }

    [Fact]
    public void SaveAsPdf_JustifiedLineKeepsTheWidthOfTheSpacesBeforeItsFirstWord() {
        using PdfPigDocument pdf = RenderTextFlow(JustifiedParagraph("  aaaa bbbb cccccccccccccccccccc", 9026 - 178 * 20) + "<w:p><w:r><w:t>Margin</w:t></w:r></w:p>", MonospacedDefaults);
        Assert.Equal(TextFlowWord(pdf, "Margin").X + 12D, TextFlowWord(pdf, "aaaa").X, 0);
    }

    private static string JustifiedParagraph(string runs, int right) => $"<w:p><w:pPr><w:ind w:right=\"{right}\"/><w:jc w:val=\"both\"/></w:pPr>" +
        string.Concat(runs.Split('|').Select(run => $"<w:r><w:t xml:space=\"preserve\">{run}</w:t></w:r>")) + "</w:p>";

    private static List<UglyToad.PdfPig.Content.Word> FirstLineWords(PdfPigDocument pdf) {
        var words = pdf.GetPage(1).GetWords().ToList();
        double top = words.Max(word => word.Letters[0].StartBaseLine.Y);
        return words.Where(word => word.Letters[0].StartBaseLine.Y > top - 1D).OrderBy(word => word.Letters[0].StartBaseLine.X).ToList();
    }
}
