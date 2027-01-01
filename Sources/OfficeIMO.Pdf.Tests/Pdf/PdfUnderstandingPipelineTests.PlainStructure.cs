using System.Linq;
using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf.Ocr;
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
    [InlineData("Office hours", "These houses are pre-", "and postwar buildings", "These houses are pre- and postwar buildings")]
    [InlineData("Every information, relation and situation", "The art of a state-of-the-", "art kitchen", "The art of a state-of-the-art kitchen")]
    [InlineData("The Saxon kings", "They spoke Anglo-", "Saxon at that time", "They spoke Anglo-Saxon at that time")]
    [InlineData("The MilTax service", "Members can use Mil-", "Tax for free", "Members can use MilTax for free")]
    [InlineData("Office hours", "The rules follow COVID-", "19 advice", "The rules follow COVID-19 advice")]
    [InlineData("Office hours", "Look at officeimo.com/pdf-", "reader for the rest", "Look at officeimo.com/pdf- reader for the rest")]
    public void HyphenAtTheEndOfALineIsReadAsTheDocumentWritesTheWord(string elsewhere, string line, string next, string expected) {
        PdfDocumentReadResult result = ReadPlain(Text(72, 700, 14, elsewhere) + Text(72, 640, 14, line, next));

        Assert.Equal(expected, Assert.Single(result.Pages).Paragraphs.Last().Text);
        Assert.Contains(expected, result.ToHtml());
        using OfficeIMO.Word.WordDocument word = result.ConvertToWordWithEvidence().Value;
        Assert.Contains(expected, ReadWordBody(word));
    }

    [Theory]
    [InlineData("a task-based plan, a task-oriented place, long-term goals", "This is a task-", "specific model", "This is a task-specific model")]
    [InlineData("a task-based plan, a well-known place, long-term goals that are specifically ours", "This is a task-", "specific model", "This is a task-specific model")]
    // A soft hyphen in the same word says nothing about its hyphen.
    [InlineData("a task\u00ADbased idea, a task-based plan, a well-known place, long-term goals that are specifically ours", "This is a task-", "specific model", "This is a task-specific model")]
    // One other word with the same first part says nothing about a second part that is no word of the document.
    [InlineData("an after-school plan, a well-known place, long-term goals after all", "We meet this after-", "noon again", "We meet this afternoon again")]
    [InlineData("a language-specific plan, a well-known place, long-term goals of one task", "This is a task-", "specific model", "This is a task-specific model")]
    [InlineData("a community-based plan, a well-known place, long-term goals based on it", "Ask a faith-", "based agency", "Ask a faith-based agency")]
    // Neither part is a word by itself, so that the second can be the rest of one.
    [InlineData("a long-standing plan, a well-known place, long-term goals", "You often misunder-", "standing it", "You often misunderstanding it")]
    // A soft hyphen only marks where a word can be divided.
    [InlineData("a task-based plan, a well-known place, long-term goals, the estab\\255lishment", "They are estab-", "lishing it", "They are establishing it")]
    // Other words end the same way, so the second part is the rest of a word.
    [InlineData("a general-purpose plan, a well-known place, long-term goals and an organization", "This is a general-", "ization here", "This is a generalization here")]
    // The same without words that have a hyphen, in a text that divides many words.
    [InlineData("they bring it along with others mit", "Man kann es mit-", "bringen und essen", "Man kann es mitbringen und essen")]
    public void HyphenOfACompoundStaysWhereTheDocumentWritesOthersLikeIt(string elsewhere, string line, string next, string expected) {
        string[] divided = { "informa|tion", "allow|ance", "depend|ent", "govern|ment", "num|ber", "pa|per", "let|ter", "win|dow", "gar|den", "sum|mer", "win|ter",
            "mar|ket", "doc|tor", "mas|ter", "sis|ter", "bro|ther", "mo|ther", "fa|ther", "cen|ter", "pic|ture" };
        string Page(int first) => string.Concat(divided.Skip(first).Take(10).Select((word, index) => Text(72, 740 - index * 65, 14,
            "The " + word.Replace("|", string.Empty) + " is here", "and more " + word.Split('|')[0] + "-", word.Split('|')[1] + " follows")));

        PdfDocumentReadResult result = ReadPlain(Page(0), Page(10), Text(72, 740, 14, elsewhere.Split(new[] { ", " }, StringSplitOptions.None)) + Text(72, 640, 14, "bringen ist gut") + Text(72, 580, 14, line, next));

        Assert.Equal(expected, result.Pages[2].Paragraphs.Last().Text);
    }

    [Fact]
    public void PieceOfAWordAtTheEndOfAPageIsNoWord() {
        string page = string.Concat(new[] { "informa-|tion", "allow-|ance", "depend-|ent" }.Select((word, index) =>
                Text(72, 700 - index * 60, 14, "The " + word.Replace("-|", string.Empty) + " is here", "and more " + word.Split('|')[0], word.Split('|')[1] + " follows"))) +
            Text(72, 480, 14, "You show an incor-", "rect number in the form") + Text(72, 400, 14, "Another line ends in incor-");

        using OfficeIMO.Word.WordDocument word = ReadPlain(page, Text(72, 700, 14, "rect is how this page goes on")).ConvertToWordWithEvidence().Value;

        Assert.Contains("You show an incorrect number", ReadWordBody(word));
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

    [Fact]
    public void NumberedRowsBelowABoldHeaderStayATable() {
        string[] names = { "apples", "pears", "plums", "cherries", "grapes", "melons", "figs", "dates" };
        string content = Text("F2", 12, 72, 700, 18, "No") + Text("F2", 12, 140, 700, 18, "Name") +
            string.Concat(names.Select((name, index) => Text(72, 682 - index * 18, 18, (index + 1).ToString()) + Text(140, 682 - index * 18, 18, name)));

        PdfLogicalTable table = Assert.Single(Assert.Single(ReadPlain(content).Pages).Tables);

        Assert.Equal(names, table.Rows.Skip(1).Select(static row => row[1].Trim()));
    }

    [Theory]
    // Text with double spacing, where the first line of a paragraph can be set in.
    [InlineData(26, 0)]
    [InlineData(26, 24)]
    [InlineData(14, 24)]
    public void WrappedLinesStayInOneParagraph(int pitch, int indent) {
        string[] first = { "The first survey of the river was made by hand and took", "nearly eleven years because the teams could only work in", "the dry season and had to carry all of their instruments" };
        string[] second = { "The second survey used boats and needed a single summer", "to measure the same length of the river and most of the", "smaller streams that reach it from the northern hills" };
        int next = 700 - pitch * 3;
        string Paragraph(string[] lines, int y) => Text(72 + indent, y, pitch, lines[0].Substring(0, lines[0].Length - (indent > 0 ? 5 : 0))) +
            Text(72, y - pitch, pitch, lines.Skip(1).ToArray());

        PdfLogicalPage page = Assert.Single(ReadPlain(Paragraph(first, 700) + Paragraph(second, next - 20)).Pages);

        Assert.Empty(page.Headings);
        Assert.Equal(2, page.Paragraphs.Count);
        Assert.EndsWith("instruments", page.Paragraphs[0].Text);
        Assert.StartsWith("The second survey", page.Paragraphs[1].Text);
    }

    [Fact]
    public void BoldLineAboveTextOfTheSameSizeIsAHeading() {
        string content = Text("F2", 12, 72, 700, 14, "Staff turnover") + Text(72, 680, 14, "Fewer people left the office this year than in any of the", "five years before, and most of them moved to another town") +
            Text("F2", 12, 72, 630, 14, "Note:") + Text(110, 630, 14, "figures are rounded");

        PdfLogicalPage page = Assert.Single(ReadPlain(content).Pages);

        Assert.Equal("Staff turnover", Assert.Single(page.Headings).Text);
    }

    [Fact]
    public void EndOfASentenceNearTheMiddleIsNotAHeading() {
        string content = Text(72, 720, 14, "The committee read the letter", "aloud before the vote and then", "asked every member about it") +
            Text(330, 660, 14, "Nobody spoke against it and", "the meeting closed an hour", "later than it was planned") +
            Text(200, 600, 14, "another meeting is planned in the spring.");

        Assert.Empty(Assert.Single(ReadPlain(content).Pages).Headings);
    }

    [Fact]
    public void BodyTextBesideSmallNotesIsNotAHeading() {
        string[] body = { "The harbour was extended twice and still could not take the", "largest ships that crossed the northern sea at that time", "so a new one was planned further along the eastern coast", "where the water is deeper and the wind comes from the land" };
        string page = Text(72, 700, 14, body) + Text(72, 600, 14, body) + Text(72, 500, 14, body);
        string notes = Text(72, 700, 14, "The harbour of the old town is described in the letters") +
            string.Concat(Enumerable.Range(1, 12).Select(static index => Text("F1", 8, 72, 660 - index * 20, 10, "Letter of the harbour master, volume " + index + ", kept in the town archive")));

        PdfDocumentReadResult result = ReadPlain(page, page, notes);

        Assert.Empty(result.Pages[2].Headings);
    }

    [Theory]
    [InlineData(660, true)]
    // At the top of the page the same text is a running header.
    [InlineData(760, false)]
    public void TextMarkedAsAnArtifactIsReportedOnlyBetweenOtherLines(int y, bool reported) {
        PdfDocumentReadResult result = ReadPlain(Text(72, 700, 14, "The first line of the page") +
            "/Artifact BMC\n" + Text(72, y, 14, "This sentence belongs to the text of the page although the file calls it", "a decoration, so whoever reads the result has to know about it") + "EMC\n" +
            Text(72, 600, 14, "The last line of the page"));

        Assert.Equal(reported, PdfReaderAdapter.ReadDocument(result).Diagnostics.Any(static item => item.Code == "pdf-body-artifact-text-omitted"));
        Assert.Equal(reported, result.ToHtmlResult().Report.Diagnostics.Any(static item => item.Code == "pdf-body-artifact-text-omitted"));
    }

    [Fact]
    public void TaggedListItemKeepsAYearAsItsNumberAndTheEndOfItsOwnText() {
        // The hyphen at the end of the second line belongs to a note beside the item.
        const string content = "/P << /MCID 0 >> BDC BT /F1 12 Tf 72 700 Td (All information is here) Tj ET EMC\n" +
            "/LBody << /MCID 1 >> BDC BT /F1 12 Tf 72 660 Td (2001. Bring paper ) Tj ET EMC /P << /MCID 2 >> BDC BT /F1 12 Tf 180 660 Td (informa-) Tj ET EMC\n" +
            "/LBody << /MCID 3 >> BDC BT /F1 12 Tf 72 646 Td (tion desk) Tj ET EMC\n";
        byte[] pdf = BuildClassicPdf(
            "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 5 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /StructParents 0 /Resources << /Font << /F1 4 0 R >> >> /Contents 6 0 R >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /StructTreeRoot /K [7 0 R 8 0 R 11 0 R] >>",
            "<< /Length " + content.Length + " >>\nstream\n" + content + "endstream",
            "<< /Type /StructElem /S /P /P 5 0 R /Pg 3 0 R /K 0 >>",
            "<< /Type /StructElem /S /L /P 5 0 R /K 9 0 R >>",
            "<< /Type /StructElem /S /LI /P 8 0 R /K 10 0 R >>",
            "<< /Type /StructElem /S /LBody /P 9 0 R /Pg 3 0 R /K [1 3] >>",
            "<< /Type /StructElem /S /P /P 5 0 R /Pg 3 0 R /K 2 >>");

        PdfLogicalListItem item = Assert.Single(Assert.Single(PdfDocument.Load(pdf).Read().Pages).ListItems);

        Assert.Equal("2001", item.Marker);
        Assert.Equal("Bring paper tion desk", item.Text);
        Assert.Equal(item.Text, string.Concat(item.Runs.Select(static run => run.Text)));
    }

    [Fact]
    public void TaggedTableThatStandsElsewhereOnTheNextPageIsKept() {
        // The row on the first page leaves out two cells; the next page shows its columns at other places.
        static string Cells(int mcid, int y, params (int X, string Text)[] cells) => string.Concat(cells.Select((cell, index) =>
            "/TD << /MCID " + (mcid + index) + " >> BDC BT /F1 12 Tf " + cell.X + " " + y + " Td (" + cell.Text + ") Tj ET EMC\n"));
        string first = Cells(0, 100, (160, "Visit"), (260, "Dose"));
        string second = Cells(0, 700, (60, "One"), (160, "Arm"), (260, "10"), (360, " ")) + Cells(4, 680, (60, "Two"), (160, "Leg"), (260, "20"), (360, " "));
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 8 0 R >>",
            "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /StructParents 0 /Resources << /Font << /F1 5 0 R >> >> /Contents 6 0 R >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /StructParents 1 /Resources << /Font << /F1 5 0 R >> >> /Contents 7 0 R >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Length " + first.Length + " >>\nstream\n" + first + "endstream",
            "<< /Length " + second.Length + " >>\nstream\n" + second + "endstream",
            "<< /Type /StructTreeRoot /K 9 0 R >>",
            "<< /Type /StructElem /S /Table /P 8 0 R /K [10 0 R 11 0 R 12 0 R] >>"
        };
        int cell = 13;
        foreach ((int row, int count) in new[] { (10, 2), (11, 4), (12, 4) }) {
            objects.Add("<< /Type /StructElem /S /TR /P 9 0 R /K [" + string.Join(" ", Enumerable.Range(cell, count).Select(static id => id + " 0 R")) + "] >>");
            cell += count;
        }
        foreach ((int row, int page, int mcid, int count) in new[] { (10, 3, 0, 2), (11, 4, 0, 4), (12, 4, 4, 4) }) {
            objects.AddRange(Enumerable.Range(mcid, count).Select(id => "<< /Type /StructElem /S /TD /P " + row + " 0 R /Pg " + page + " 0 R /K " + id + " >>"));
        }

        PdfDocumentReadResult result = PdfDocument.Load(BuildClassicPdf(objects.ToArray())).Read();

        Assert.Equal(string.Empty, string.Join(" | ", result.TaggedTableDiagnostics.Select(static item => item.Reason + ": " + item.Message)));
        Assert.All(result.Pages, static page => Assert.Equal("tagged-structure", Assert.Single(page.Tables).DetectionKind));
    }

    [Fact]
    public async Task OmittedBodyTextIsStillReportedAfterRecognition() {
        string content = Text(72, 700, 14, "The first line of the page") + "/Artifact BMC\n" +
            Text(72, 660, 14, "This sentence belongs to the text of the page although the file calls it", "a decoration, so whoever reads the result has to know about it") + "EMC\n" +
            Text(72, 600, 14, "The last line of the page") + "q 400 0 0 300 72 200 cm /Im0 Do Q\n";
        byte[] pdf = BuildClassicPdf(
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> /XObject << /Im0 6 0 R >> >> /Contents 5 0 R >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Length " + content.Length + " >>\nstream\n" + content + "endstream",
            "<< /Type /XObject /Subtype /Image /Width 20 /Height 13 /ColorSpace /DeviceGray /BitsPerComponent 8 /Length 260 >>\nstream\n" + new string('A', 260) + "\nendstream");
        var engine = new OfficeIMO.Ocr.DelegateOcrEngine("fixture", static (_, _) => Task.FromResult(new OfficeIMO.Ocr.OcrResult {
            Spans = new[] { new OfficeIMO.Ocr.OcrTextSpan {
                Level = OfficeIMO.Ocr.OcrTextSpanLevel.Word, Text = "Recognized", Confidence = 1D, CoordinateUnit = OfficeIMO.Ocr.OcrCoordinateUnit.Normalized,
                Region = new OfficeIMO.Ocr.OcrRegion { X = .3, Y = .5, Width = .2, Height = .03 }
            } }
        }));

        PdfDocumentReadResult result = (await PdfDocument.Load(pdf).ReadWithOcrAsync(engine)).Document;

        Assert.Contains("Recognized", result.Text);
        Assert.Contains(PdfReaderAdapter.ReadDocument(result).Diagnostics, static item => item.Code == "pdf-body-artifact-text-omitted");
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
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>"
        };
        foreach (string content in contents) {
            objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents " + (objects.Count + 2) + " 0 R >>");
            objects.Add("<< /Length " + content.Length + " >>\nstream\n" + content + "endstream");
        }
        return PdfDocument.Load(BuildClassicPdf(objects.ToArray())).Read();
    }
}
