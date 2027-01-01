using OfficeIMO.Word;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordPdfWordLayoutTests {
    private const string KeepNext = "<w:keepNext/>";

    // A kept heading, a kept paragraph of some lines and the line they lead to. The page has room for the heading and some of the
    // lines. Words in the lines of the paragraph tell which of them the first page shows.
    private static string KeptOnFirstPage(WordCompatibilityMode mode, int lines, int room, bool widows, string properties = "") {
        string control = properties + (widows ? "<w:widowControl/>" : "<w:widowControl w:val=\"0\"/>");
        string text = string.Concat(Enumerable.Range(1, lines - 1).Select(line => $"<w:r><w:t>C{line}</w:t><w:br/></w:r>"));
        using PdfPigDocument pdf = RenderIn(mode, Exact("FILL", 769D - 20D * (room + 1)) + Exact("HEAD", 20D, KeepNext) +
            Exact("C" + lines, 20D, KeepNext + control, text) + Exact("TAIL", 20D, KeepNext) + Exact("END", 20D));
        return string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text).Where(word => word != "FILL"));
    }

    // Word divides a group of kept paragraphs inside a paragraph that the end of the page divides. Since Word 2013 a paragraph that
    // fits also gives its last lines to the next page when the text it leads to starts there.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 5, 3, true, "HEAD C1 C2 C3")]
    [InlineData(WordCompatibilityMode.Word2013, 5, 4, true, "HEAD C1 C2 C3")]
    [InlineData(WordCompatibilityMode.Word2013, 5, 5, true, "HEAD C1 C2 C3")]
    [InlineData(WordCompatibilityMode.Word2013, 5, 5, false, "HEAD C1 C2 C3 C4")]
    [InlineData(WordCompatibilityMode.Word2013, 3, 3, true, "")]
    [InlineData(WordCompatibilityMode.Word2013, 2, 2, false, "HEAD C1")]
    [InlineData(WordCompatibilityMode.Word2010, 5, 4, false, "HEAD C1 C2 C3 C4")]
    [InlineData(WordCompatibilityMode.Word2010, 5, 3, true, "HEAD C1 C2 C3")]
    [InlineData(WordCompatibilityMode.Word2010, 5, 5, true, "")]
    public void SaveAsPdf_KeptParagraphsDivideInsideOneOfThem(WordCompatibilityMode mode, int lines, int room, bool widows, string expected) =>
        Assert.Equal(expected, KeptOnFirstPage(mode, lines, room, widows));

    [Fact]
    public void SaveAsPdf_KeptParagraphWithItsLinesTogetherMovesWithItsGroup() =>
        Assert.Equal(string.Empty, KeptOnFirstPage(WordCompatibilityMode.Word2013, 5, 4, true, "<w:keepLines/>"));

    // Kept paragraphs that fill more than a page start on the next one and then run on like other text.
    [Fact]
    public void SaveAsPdf_KeptParagraphsLongerThanAPageMoveOnce() {
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Exact("FILL", 400D) +
            string.Concat(Enumerable.Range(1, 50).Select(line => Exact("K" + line, 20D, KeepNext))) + Exact("END", 20D));
        Assert.Equal(new[] { "FILL", "K1 K38", "K39 END" }, pdf.GetPages().Select(page => page.GetWords().Select(word => word.Text).ToList())
            .Select(words => words.Count == 1 ? words[0] : words[0] + " " + words[words.Count - 1]));
    }
}
