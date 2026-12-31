using System.Linq;
using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Reader.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>The structure of files without tags, read from where their text stands and how it looks.</summary>
public partial class PdfUnderstandingPipelineTests {
    [Theory]
    [InlineData("All information is free", "This list has more informa-", "tion for the reader", "This list has more information for the reader")]
    [InlineData("One well-known place", "It became a well-", "known place for all", "It became a well-known place for all")]
    [InlineData("The pre- and postwar years", "These houses are pre-", "and postwar buildings", "These houses are pre- and postwar buildings")]
    [InlineData("Office hours", "Look at officeimo.com/pdf-", "reader for the rest", "Look at officeimo.com/pdf- reader for the rest")]
    public void HyphenAtTheEndOfALineIsReadAsTheDocumentWritesTheWord(string elsewhere, string line, string next, string expected) {
        PdfDocumentReadResult result = ReadPlain(Text(72, 700, 14, elsewhere) + Text(72, 640, 14, line, next));

        Assert.Equal(expected, Assert.Single(result.Pages).Paragraphs.Last().Text);
        Assert.Contains(expected, result.ToHtml());
        using OfficeIMO.Word.WordDocument word = result.ConvertToWordWithEvidence().Value;
        Assert.Contains(expected, ReadWordBody(word));
    }

    [Theory]
    [InlineData("The agency reported these results in", "2019. The next survey follows in spring")]
    [InlineData("This rule applies to every member (article", "4), which also names the exceptions")]
    public void LineThatContinuesASentenceIsNotAListItem(string line, string next) {
        PdfLogicalPage page = Assert.Single(ReadPlain(Text(72, 700, 14, line, next)).Pages);

        Assert.Empty(page.ListItems);
        Assert.Equal(line + " " + next, Assert.Single(page.Paragraphs).Text);
    }

    [Theory]
    [InlineData("Annual report", "Chapter on trade", 760)]
    [InlineData("- {0} -", "- {0} -", 40)]
    // Wide margins: the header is far from the edge of the sheet but right above the text area.
    [InlineData("Annual report", "Annual report", 655)]
    public void RunningLinesOfOddAndEvenPagesStayOutOfTheBody(string odd, string even, int y) {
        string[] subjects = { "Rivers", "Mountains", "Harbours", "Railways", "Forests", "Bridges", "Lakes" };
        string[] pages = subjects.Select((subject, index) =>
            Text(150, y, 14, string.Format(index % 2 == 0 ? odd : even, index + 1)) +
            Text(150, 620, 14, subject + " shape the land around them and", "the towns that people build there") +
            Text(150, 400, 14, "Most " + subject.ToLowerInvariant() + " are older than the maps", "that show where they are") +
            Text(150, 180, 14, "Nobody counted the " + subject.ToLowerInvariant() + " before", "the first survey was made")).ToArray();

        PdfDocumentReadResult result = ReadPlain(pages);

        Assert.All(result.Pages, page => {
            string running = string.Format(page.PageNumber % 2 == 1 ? odd : even, page.PageNumber).Trim('-', ' ');
            Assert.DoesNotContain(page.Paragraphs, paragraph => paragraph.Text.Contains(running, StringComparison.Ordinal));
            Assert.DoesNotContain(page.ListItems, item => item.Text.Contains(running, StringComparison.Ordinal));
            Assert.DoesNotContain(page.Headings, heading => heading.Text.Contains(running, StringComparison.Ordinal));
        });
    }

    [Fact]
    public void RowsWithDotLeadersFormOneTable() {
        string[] goods = { "Coffee", "Green tea", "Lemonade", "Water" };
        string[] prices = { "4.50", "3.20", "3.90", "1.10" };
        string content = string.Concat(goods.Select((name, index) => LeaderRow(name, prices[index], 700 - index * 26)));

        PdfLogicalTable table = Assert.Single(Assert.Single(ReadPlain(content).Pages).Tables);

        Assert.Equal(goods, table.Rows.Select(static row => row[0].Trim()));
        Assert.Equal(prices, table.Rows.Select(static row => row[1].Trim()));
    }

    [Fact]
    public void ContentsWithoutATitleOrLinksAreNotTables() {
        string[] titles = { "Origins", "Early trade", "New harbours", "The railway", "Modern times", "Sources", "Index" };
        string contents = string.Concat(titles.Select((title, index) => LeaderRow(title, (index + 2).ToString(), 700 - index * 26)));
        string[] pages = new[] { contents }.Concat(Enumerable.Range(2, 8).Select(static page => Text(72, 700, 14, "Plain text of sheet " + page))).ToArray();

        PdfLogicalPage first = ReadPlain(pages).Pages[0];

        Assert.Empty(first.Tables);
        Assert.Equal(titles, first.ListItems.Where(static item => item.IsContentsEntry).Select(static item => item.Text));
    }

    [Fact]
    public void LineNumbersInTheMarginDoNotMakeATable() {
        string[] words = { "The council shall", "publish the plan and", "send it to every", "member who asks for", "a copy before the", "end of the year and", "keep one copy in the", "archive so that all", "who live in the town", "can read it there" };
        string content = string.Concat(words.Select((text, index) => Text(72, 700 - index * 24, 24, (index + 1).ToString()) + Text(110, 700 - index * 24, 24, text)));

        PdfLogicalPage page = Assert.Single(ReadPlain(content).Pages);

        Assert.Empty(page.Tables);
    }

    private static string LeaderRow(string name, string value, int y) =>
        Text(72, y, 14, name) + Text(160, y, 14, new string('.', 60)) + Text(400, y, 14, value);

    private static string Text(int x, int y, int pitch, params string[] lines) => Text("F1", 12, x, y, pitch, lines);

    private static string Text(string font, int size, int x, int y, int pitch, params string[] lines) {
        var content = new StringBuilder("BT /").Append(font).Append(' ').Append(size).Append(" Tf ").Append(x).Append(' ').Append(y).Append(" Td ");
        for (int index = 0; index < lines.Length; index++) {
            if (index > 0) content.Append("0 -").Append(pitch).Append(" Td ");
            content.Append('(').Append(lines[index].Replace("(", "\\(").Replace(")", "\\)")).Append(") Tj ");
        }
        return content.Append("ET\n").ToString();
    }

    /// <summary>Reads untagged pages; F1 is the regular font and F2 the bold one.</summary>
    private static PdfDocumentReadResult ReadPlain(params string[] contents) {
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [" + string.Join(" ", contents.Select(static (_, index) => 5 + index * 2 + " 0 R")) + "] /Count " + contents.Length + " >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>"
        };
        foreach (string content in contents) {
            objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents " + (objects.Count + 2) + " 0 R >>");
            objects.Add("<< /Length " + content.Length + " >>\nstream\n" + content + "endstream");
        }
        return PdfDocument.Load(BuildClassicPdf(objects.ToArray())).Read();
    }
}
