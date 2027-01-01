using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

// Fields, lists and lines whose content or place depends on where the text around them stands.
public sealed partial class WordPdfWordLayoutTests {
    private static string FieldRuns(string code, string stored) => "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> " + code +
        " </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>" + stored + "</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    // The first page has two headings, the second one and the third none. A field shows the first heading of its page, with \l the
    // last one, and on a page without any the one before it. A style the document does not have keeps the stored text.
    [Theory]
    [InlineData("STYLEREF \"heading 1\"", "ALPHA", "GAMMA", "GAMMA")]
    [InlineData("STYLEREF 1 \\* MERGEFORMAT", "ALPHA", "GAMMA", "GAMMA")]
    [InlineData("STYLEREF \"Heading 1\" \\l", "BETA", "GAMMA", "GAMMA")]
    [InlineData("STYLEREF \"No such style\"", "STORED", "STORED", "STORED")]
    [InlineData("STYLEREF \"heading 1\" \\n", "STORED", "STORED", "STORED")]
    public void SaveAsPdf_HeaderFieldShowsTheHeadingOfItsPage(string field, params string[] expected) {
        static string Heading(string text, bool newPage = false) =>
            Line("<w:pStyle w:val=\"Heading1\"/>" + (newPage ? "<w:pageBreakBefore/>" : null), text);
        using PdfPigDocument pdf = Render(Heading("ALPHA") + Heading("BETA") + Heading("GAMMA", newPage: true) + Line("<w:pageBreakBefore/>", "TEXT"),
            "<w:p>" + FieldRuns(field, "STORED") + "</w:p>");
        Assert.Equal(3, pdf.NumberOfPages);
        Assert.Equal(expected, pdf.GetPages().Select(page => page.GetWords().OrderByDescending(word => word.BoundingBox.Bottom).First().Text));
    }

    // Without a heading on its page a field shows the one before it, and the next one as long as there is none.
    [Fact]
    public void SaveAsPdf_HeaderFieldShowsTheNearestHeading() {
        static string Page(string content) => Line("<w:pageBreakBefore/>", "TEXT") + content;
        using PdfPigDocument pdf = Render(Line(string.Empty, "TEXT") + Page("") + Page(Line("<w:pStyle w:val=\"Heading1\"/>", "ALPHA") + Line("<w:pStyle w:val=\"Heading1\"/>", "BETA")) + Page("") + Page(""),
            "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "</w:p>");
        Assert.Equal(new[] { "ALPHA", "ALPHA", "ALPHA", "BETA", "BETA" }, pdf.GetPages().Select(page => page.GetWords().OrderByDescending(word => word.BoundingBox.Bottom).First().Text));
    }

    // The pages of a heading that page breaks split all show it. The breaks it starts with only begin it: on their page it is the last
    // heading, but not yet the first. A heading without text leaves the field empty.
    [Theory]
    [InlineData("{1}ALPHA</w:t>{0}<w:t>BETA</w:t>", "ALPHA BETA/ALPHA BETA", "ALPHA BETA/NEXT")]
    [InlineData("{1}ALPHA </w:t></w:r><w:r>{0}</w:r><w:r>{1} BETA </w:t>", "ALPHA BETA/ALPHA BETA", "ALPHA BETA/NEXT")]
    [InlineData("{1}A </w:t>{0}{1}B </w:t>{0}<w:t>C</w:t>", "A B C/A B C", "A B C/A B C", "A B C/NEXT")]
    [InlineData("{0}<w:t>BETA</w:t>", "ONE/BETA", "BETA/NEXT")]
    [InlineData("{0}{0}<w:t>BETA</w:t>", "ONE/BETA", "BETA/BETA", "BETA/NEXT")]
    [InlineData("{1} </w:t>{0}<w:t>BETA</w:t>", "BETA/BETA", "BETA/NEXT")]
    [InlineData("{0}", "/", "NEXT/NEXT")]
    public void SaveAsPdf_HeaderFieldsShowAHeadingWithAPageBreak(string heading, params string[] expected) {
        using PdfPigDocument pdf = Render(Line("<w:pStyle w:val=\"Heading1\"/>", "ONE") + Line("<w:pageBreakBefore/>", "TEXT") +
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r>" + string.Format(heading, "<w:br w:type=\"page\"/>", "<w:t xml:space=\"preserve\">") + "</w:r></w:p>" +
            Line("<w:pStyle w:val=\"Heading1\"/>", "NEXT") + Line("<w:pageBreakBefore/>", "TEXT"),
            "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "<w:r><w:t>/</w:t></w:r>" + FieldRuns("STYLEREF 1 \\l", "STORED") + "</w:p>");
        Assert.Equal(new[] { "ONE/ONE" }.Concat(expected).Append("NEXT/NEXT"), ReadHeaders(pdf));
    }

    // A heading that runs over the end of a page is on both pages, also where another one follows.
    [Fact]
    public void SaveAsPdf_HeaderFieldShowsAHeadingThatRunsOverThePageEnd() {
        const double lineHeight = 200D;
        string heading = "<w:pStyle w:val=\"Heading1\"/><w:keepLines w:val=\"0\"/><w:keepNext w:val=\"0\"/><w:widowControl w:val=\"0\"/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"" + lineHeight * 20D + "\" w:lineRule=\"exact\"/>";
        string text = string.Join("<w:br/>", Enumerable.Repeat("<w:t>A</w:t>", 4));
        using PdfPigDocument pdf = Render("<w:p><w:pPr>" + heading + "</w:pPr><w:r>" + text + "</w:r></w:p>" + Line(heading, "NEXT"),
            "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "<w:r><w:t>/</w:t></w:r>" + FieldRuns("STYLEREF 1 \\l", "STORED") + "</w:p>");
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("A/NEXT", pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    // A heading at the end of a page can move on because it makes the header higher, and back once the header no longer shows it.
    [Fact]
    public void SaveAsPdf_HeadingThatItsHeaderMovesStillExports() {
        const int lines = 32;
        string heading = "<w:pStyle w:val=\"Heading1\"/><w:keepLines/>" + Exact20;
        using PdfPigDocument pdf = Render(Line(heading, "ONE") + Line("<w:pageBreakBefore/>" + Exact20, "TEXT") + string.Concat(Enumerable.Repeat(Line(Exact20, "TEXT"), lines - 1)) +
            "<w:p><w:pPr>" + heading + "</w:pPr><w:r>" + string.Join("<w:br/>", Enumerable.Repeat("<w:t>TWO</w:t>", 4)) + "</w:r></w:p>",
            "<w:p><w:pPr>" + Exact20 + "</w:pPr>" + FieldRuns("STYLEREF 1", "STORED") + "</w:p>", "<w:p><w:pPr>" + Exact20 + "</w:pPr>" + FieldRuns("NUMPAGES", "9") + "</w:p>");
        Assert.All(Enumerable.Range(1, pdf.NumberOfPages), page =>
            Assert.Equal(pdf.NumberOfPages.ToString(System.Globalization.CultureInfo.InvariantCulture), pdf.GetPage(page).GetWords().OrderBy(word => word.BoundingBox.Bottom).First().Text));
        Assert.Equal(lines, Enumerable.Range(1, pdf.NumberOfPages).Sum(page => pdf.GetPage(page).GetWords().Count(word => word.Text == "TEXT")));
    }

    // On the page after a break, the field shows what is there of a text with a character style, and with \l all of the text.
    [Theory]
    [InlineData("<w:t>A</w:t>{0}<w:t>B</w:t>{0}<w:t>C</w:t>", "A B C/A B C", "B C/A B C", "C/A B C")]
    [InlineData("{0}<w:t>B</w:t>", "B/B", "B/B")]
    [InlineData("<w:t>A</w:t>{0}", "A/A", "A/A")]
    public void SaveAsPdf_HeaderFieldsShowMarkedTextWithAPageBreak(string text, params string[] expected) {
        const string style = "<w:style w:type=\"character\" w:customStyle=\"1\" w:styleId=\"Mark\"><w:name w:val=\"Mark\"/></w:style>";
        using WordDocument document = Load("<w:p><w:r><w:t xml:space=\"preserve\">START </w:t></w:r><w:r><w:rPr><w:rStyle w:val=\"Mark\"/></w:rPr>" + string.Format(text, "<w:br w:type=\"page\"/>") +
            "</w:r><w:r><w:t xml:space=\"preserve\"> END</w:t></w:r></w:p>",
            "<w:p>" + FieldRuns("STYLEREF Mark", "STORED") + "<w:r><w:t>/</w:t></w:r>" + FieldRuns("STYLEREF Mark \\l", "STORED") + "</w:p>", styles: style);
        using PdfPigDocument pdf = Export(document);
        Assert.Equal(expected, ReadHeaders(pdf));
    }

    // The line breaks and tabs of a heading are in the field too.
    [Fact]
    public void SaveAsPdf_HeaderFieldKeepsTheLineBreaksOfAHeading() {
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>A</w:t><w:br/><w:t>B</w:t></w:r></w:p>", "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "</w:p>");
        var words = pdf.GetPage(1).GetWords().Take(2).ToList();
        Assert.Equal(new[] { "A", "B" }, words.Select(word => word.Text));
        Assert.True(words[0].Letters[0].StartBaseLine.Y - words[1].Letters[0].StartBaseLine.Y > 5D);
    }

    private static string[] ReadHeaders(PdfPigDocument pdf) => pdf.GetPages().Select(page => string.Join(" ",
        page.GetWords().Where(word => word.Letters[0].StartBaseLine.Y > PageHeight - Margin).Select(word => word.Text))).ToArray();

    // Page references show the pages of the bookmarks around a page break, also where the reference stands behind one itself. A break is
    // on the page it ends, and the mark of its paragraph with it.
    [Fact]
    public void SaveAsPdf_PageReferencesAroundAPageBreakShowTheirPages() {
        const string pageBreak = "<w:r><w:br w:type=\"page\"/></w:r>";
        static string Bookmark(int id) => $"<w:bookmarkStart w:id=\"{id}\" w:name=\"target{id}\"/><w:bookmarkEnd w:id=\"{id}\"/>";
        static string Word(string text) => "<w:r><w:t>" + text + "</w:t></w:r>";
        string references = string.Join("<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>", Enumerable.Range(1, 8).Select(id => FieldRuns("PAGEREF target" + id, "99")));
        using PdfPigDocument pdf = Render("<w:p>" + references + pageBreak + references + "</w:p>" +
            "<w:p>" + Bookmark(1) + Word("FIRST") + Bookmark(2) + pageBreak + Bookmark(3) + Word("SECOND") + pageBreak + Bookmark(4) + Word("THIRD") + Bookmark(5) + "</w:p>" +
            Line(string.Empty, "TEXT") + "<w:p>" + pageBreak + Word("LAST") + Bookmark(6) + "</w:p><w:p>" + Bookmark(7) + pageBreak + Bookmark(8) + "</w:p>" + Line(string.Empty, "END"));
        string[] pages = { "2", "2", "3", "4", "4", "5", "5", "5" };
        Assert.Equal(pages, pdf.GetPage(1).GetWords().Select(word => word.Text));
        Assert.Equal(pages.Append("FIRST"), pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    // A bookmark around text is on the page of the text, although it starts with a page break or at the end of the paragraph before.
    [Theory]
    [InlineData("<w:p>{1}{0}</w:p><w:p><w:r><w:t>TARGET</w:t></w:r>{2}</w:p>", "2")]
    [InlineData("<w:p>{1}{0}</w:p><w:p/><w:p>{0}<w:r><w:t>TARGET</w:t></w:r>{2}</w:p>", "3")]
    [InlineData("<w:p><w:r><w:t>TEXT</w:t></w:r>{1}</w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>TARGET</w:t></w:r>{2}</w:p>", "2")]
    [InlineData("<w:p>{1}{0}</w:p>{2}<w:p><w:r><w:t>TEXT</w:t></w:r></w:p>", "1")]
    [InlineData("<w:p>{1}<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>{0}<w:r><w:t>TEXT</w:t></w:r>{2}</w:p>", "1")]
    [InlineData("<w:p>{1}<w:r><w:br/></w:r>{0}<w:r><w:t>TEXT</w:t></w:r>{2}</w:p>", "1")]
    [InlineData("<w:p>{0}</w:p><w:p>{1}<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>{2}</w:p>", "2")]
    [InlineData("<w:p>{0}<w:r><w:t>TEXT</w:t></w:r>{1}<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>{2}</w:p>", "2")]
    public void SaveAsPdf_PageReferenceToABookmarkThatStartsWithAPageBreak(string content, string expected) {
        using PdfPigDocument pdf = Render("<w:p>" + FieldRuns("PAGEREF target", "99") + "</w:p>" +
            string.Format(content, "<w:r><w:br w:type=\"page\"/></w:r>", "<w:bookmarkStart w:id=\"1\" w:name=\"target\"/>", "<w:bookmarkEnd w:id=\"1\"/>"));
        Assert.Equal(expected, pdf.GetPage(1).GetWords().First().Text);
    }

    // The bar beside a changed line that moved below a floating object is as high as the line, without the room the object takes.
    [Fact]
    public void SaveAsPdf_ChangeBarOfALineBelowAFloatingObjectIsAsHighAsTheLine() {
        string shape = "<w:r>" + AnchoredShape(5, 0, 100D, "FFFF00", null, "t").Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>") + "</w:r>";
        using WordDocument document = Load("<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"2200\" w:lineRule=\"exact\"/></w:pPr>" + shape + "<w:r><w:t>FIRST</w:t></w:r></w:p>" +
            "<w:p><w:pPr>" + Exact20 + "</w:pPr><w:ins w:id=\"7\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\"><w:r><w:t>SECOND</w:t></w:r></w:ins></w:p>");
        using PdfPigDocument pdf = Export(document, markup: WordPdfMarkupView.Inline);
        var bar = Assert.Single(pdf.GetPage(1).Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle()!.Value), box => box is { Width: < 1.5D, Height: > 5D });
        // The shape ends 250 points below the top of the page.
        Assert.Equal(PageHeight - 250D, bar.Top, 0.05D);
        Assert.Equal(20D, bar.Height, 0.05D);
    }

    // A heading that shows a document property counts for its page like any other, with the value it shows.
    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:t xml:space=\"preserve\">PART </w:t></w:r>")]
    public void SaveAsPdf_HeaderFieldShowsThePropertyInAHeading(string text) {
        using WordDocument document = Load(Line("<w:pStyle w:val=\"Heading1\"/>", "ONE") + "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:pageBreakBefore/></w:pPr>" + text + BoundTitle("<w:r><w:t>STORED</w:t></w:r>") + "</w:p>",
            "<w:p>" + FieldRuns("STYLEREF 1", "OLD") + "</w:p>");
        document.Properties.Title = "TITLE";
        using PdfPigDocument pdf = Export(document);
        Assert.Equal(new[] { "ONE", text.Length > 0 ? "PART TITLE" : "TITLE" }, ReadHeaders(pdf));
    }

    // The entry that a drop-down field shows takes the place of all it stores, a document property and a line break included.
    [Fact]
    public void SaveAsPdf_FormFieldLeavesOutThePropertyInItsStoredResult() {
        string field = FormField("FORMDROPDOWN", "<w:ddList><w:result w:val=\"1\"/><w:listEntry w:val=\"FIRST\"/><w:listEntry w:val=\"SECOND\"/></w:ddList>", "<w:t>STORED</w:t>");
        field = field.Replace("<w:r><w:t>STORED</w:t></w:r>", BoundTitle("<w:r><w:t>STORED</w:t></w:r>") + "<w:br/>");
        Assert.Contains("<w:sdt>", field);
        using WordDocument document = Load("<w:p>" + field + "<w:r><w:t xml:space=\"preserve\"> END</w:t></w:r></w:p>");
        document.Properties.Title = "TITLE";
        using PdfPigDocument pdf = Export(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.Equal(new[] { "SECOND", "END" }, words.Select(word => word.Text));
        Assert.Equal(words[0].Letters[0].StartBaseLine.Y, words[1].Letters[0].StartBaseLine.Y, 1D);
    }

    private static string BoundTitle(string content, string format = "") => "<w:sdt><w:sdtPr>" + format + "<w:alias w:val=\"Title\"/><w:dataBinding w:xpath=\"/ns1:coreProperties[1]/ns0:title[1]\" w:storeItemID=\"{6C3C8BC8-F283-45AE-878A-BAB7291924A1}\"/><w:text/></w:sdtPr><w:sdtContent>" +
        content + "</w:sdtContent></w:sdt>";

    // Word gives the value of a property the formatting of its control, whatever the stored text had: hidden, deleted or in another color.
    [Theory]
    [InlineData("<w:r><w:rPr><w:color w:val=\"00FF00\"/></w:rPr><w:t>OLD</w:t></w:r>")]
    [InlineData("<w:r><w:rPr><w:vanish/></w:rPr><w:t>HIDDEN</w:t></w:r><w:r><w:rPr><w:color w:val=\"00FF00\"/></w:rPr><w:t>OLD</w:t></w:r>")]
    [InlineData("<w:r><w:rPr><w:vanish/></w:rPr><w:t>HIDDEN</w:t></w:r>")]
    [InlineData("<w:r><w:rPr><w:vanish/></w:rPr><w:t>TITLE</w:t></w:r>")]
    [InlineData("<w:r><w:rPr><w:vanish/></w:rPr><w:t>HIDDEN</w:t></w:r><w:del w:id=\"9\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:rPr><w:color w:val=\"00FF00\"/></w:rPr><w:delText>OLD</w:delText></w:r></w:del>")]
    public void SaveAsPdf_PropertyTakesTheFormattingOfItsControl(string stored) {
        foreach (string format in new[] { "", "<w:rPr><w:color w:val=\"FF0000\"/></w:rPr>" })
            foreach (bool block in new[] { false, true }) {
                using WordDocument document = Load(Line(string.Empty, "PLAIN") + (block ? BoundTitle("<w:p>" + stored + "</w:p>", format) : "<w:p>" + BoundTitle(stored, format) + "</w:p>"));
                document.Properties.Title = "TITLE";
                using PdfPigDocument pdf = Export(document);
                var words = pdf.GetPage(1).GetWords().ToList();
                Assert.Equal(new[] { "PLAIN", "TITLE" }, words.Select(word => word.Text));
                var color = words[1].Letters[0].Color.ToRGBValues();
                Assert.Equal(format.Length > 0 ? (1D, 0D, 0D) : words[0].Letters[0].Color.ToRGBValues(), color);
            }
    }

    // Text that already shows the property keeps its own formatting.
    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:rPr><w:vanish/></w:rPr><w:t>HIDDEN</w:t></w:r>")]
    public void SaveAsPdf_CurrentTextOfAPropertyKeepsItsFormatting(string before) {
        foreach (bool block in new[] { false, true }) {
            string stored = before + "<w:r><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><w:t>TITLE</w:t></w:r>";
            using WordDocument document = Load(block ? BoundTitle("<w:p>" + stored + "</w:p>") : "<w:p>" + BoundTitle(stored) + "</w:p>");
            document.Properties.Title = "TITLE";
            using PdfPigDocument pdf = Export(document);
            var word = Assert.Single(pdf.GetPage(1).GetWords());
            Assert.Equal("TITLE", word.Text);
            Assert.Equal((1D, 0D, 0D), word.Letters[0].Color.ToRGBValues());
        }
    }

    // The result of a header field can end in the next paragraph. The text it stores there goes with the rest of it.
    [Fact]
    public void SaveAsPdf_HeaderFieldReplacesAStoredResultOfTwoParagraphs() {
        string field = FieldRuns("STYLEREF 1", "STORED");
        int end = field.LastIndexOf("<w:r>", StringComparison.Ordinal);
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>HEADING</w:t></w:r></w:p>",
            "<w:p>" + field.Substring(0, end) + "</w:p><w:p><w:r><w:t>STORED</w:t></w:r>" + field.Substring(end) + "<w:r><w:t xml:space=\"preserve\"> TAIL</w:t></w:r></w:p>");
        Assert.Equal("HEADING TAIL HEADING", string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text)));
    }

    // The value of a header field takes the place of the whole result, also of a field in it and of the text after that one.
    [Theory]
    [InlineData("STYLEREF 1")]
    [InlineData("PAGE")]
    public void SaveAsPdf_HeaderFieldReplacesAStoredResultWithAFieldInIt(string field) {
        string result = "OLD</w:t></w:r>" + FieldRuns("QUOTE INNER", "INNER") + "<w:r><w:t>REST";
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>1</w:t></w:r></w:p>",
            "<w:p>" + FieldRuns(field, result) + "<w:r><w:t xml:space=\"preserve\"> END</w:t></w:r></w:p>");
        Assert.Equal(new[] { "1", "END", "1" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // A header field shows the current number of a page reference in its heading, as the heading does.
    [Fact]
    public void SaveAsPdf_HeaderFieldShowsTheCurrentPageReferenceOfAHeading() {
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t xml:space=\"preserve\">SEE </w:t></w:r>" + FieldRuns("PAGEREF target", "9") + "</w:p>" +
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/><w:r><w:t>TEXT</w:t></w:r></w:p>",
            "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "</w:p>");
        Assert.Equal("SEE 2 SEE 2", string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text)));
    }

    // Word keeps the stored result of a heading or page reference that a tracked change deleted, and brings an inserted one up to date.
    [Theory]
    [InlineData("del", "delInstrText", "delText", "OLD SEE 9 TEXT")]
    [InlineData("moveFrom", "instrText", "t", "OLD SEE 9 TEXT")]
    [InlineData("ins", "instrText", "t", "TEXT SEE 1 TEXT")]
    public void SaveAsPdf_DeletedReferenceKeepsItsStoredResult(string change, string code, string text, string expected) {
        string Tracked(string field) => "<w:" + change + " w:id=\"7\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\">" +
            field.Replace("w:instrText", "w:" + code).Replace("<w:t>", "<w:" + text + ">").Replace("</w:t>", "</w:" + text + ">") + "</w:" + change + ">";
        using WordDocument document = Load("<w:p><w:r><w:t xml:space=\"preserve\">SEE </w:t></w:r>" + Tracked(FieldRuns("PAGEREF target", "9")) + "</w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/><w:r><w:t>TEXT</w:t></w:r></w:p>",
            "<w:p>" + Tracked(FieldRuns("STYLEREF 1", "OLD")) + "</w:p>");
        using PdfPigDocument pdf = Export(document, markup: WordPdfMarkupView.Inline);
        Assert.Equal(expected, string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text)));
    }

    // A heading that starts with a form field, or holds nothing else, counts for the pages from its own on.
    [Theory]
    [InlineData("FORMCHECKBOX", "<w:checkBox><w:sizeAuto/><w:default w:val=\"1\"/></w:checkBox>", "END")]
    [InlineData("FORMCHECKBOX", "<w:checkBox><w:sizeAuto/><w:default w:val=\"1\"/></w:checkBox>", "")]
    [InlineData("FORMDROPDOWN", "<w:ddList><w:listEntry w:val=\"FIRST\"/></w:ddList>", "")]
    public void SaveAsPdf_HeaderFieldShowsAHeadingThatStartsWithAFormField(string code, string state, string text) {
        string heading = "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:pageBreakBefore/></w:pPr>" + FormField(code, state, "") + "<w:r><w:t>" + text + "</w:t></w:r></w:p>";
        foreach (string body in new[] { heading, Table(200D, Row(Cell(200D, heading.Replace("<w:pageBreakBefore/>", "")))) }) {
            using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>EARLIER</w:t></w:r></w:p>" + Line("<w:pageBreakBefore/>", "TEXT") + body + Line("<w:pageBreakBefore/>", "LAST"),
                "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "<w:r><w:t>;</w:t></w:r></w:p>");
            Assert.Equal(text + ";", pdf.GetPages().Last().GetWords().First().Text);
        }
    }

    // A shape beside the last line of a header stands where it does without the field, whose stored text is shorter than the heading.
    [Fact]
    public void SaveAsPdf_LineRelativeShapeInAHeaderCountsTheTextThatAFieldShows() {
        string heading = string.Join(" ", Enumerable.Repeat("HEADING", 20));
        double Top(string text) {
            using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>" + heading + "</w:t></w:r></w:p>",
                "<w:p>" + text + "<w:r>" + LineRelativeRectangle() + "</w:r></w:p>");
            return RedPath(pdf).GetBoundingRectangle()!.Value.Top;
        }
        Assert.Equal(Top("<w:r><w:t>" + heading + "</w:t></w:r>"), Top(FieldRuns("STYLEREF 1", "X")), 1);
    }

    // What stands beside a page or heading field in a header is drawn as in a paragraph without such a field.
    [Theory]
    [InlineData("form", "SECOND")]
    [InlineData("control", "TITLE")]
    [InlineData("ruby", "BASE")]
    [InlineData("break", "")]
    public void SaveAsPdf_HeaderFieldKeepsTheContentBesideIt(string content, string expected) {
        string neighbor = content switch {
            "form" => FormField("FORMDROPDOWN", "<w:ddList><w:result w:val=\"1\"/><w:listEntry w:val=\"FIRST\"/><w:listEntry w:val=\"SECOND\"/></w:ddList>", "<w:t>STORED</w:t>"),
            "control" => "<w:sdt><w:sdtPr><w:alias w:val=\"Title\"/><w:dataBinding w:xpath=\"/ns1:coreProperties[1]/ns0:title[1]\" w:storeItemID=\"{6C3C8BC8-F283-45AE-878A-BAB7291924A1}\"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>STORED</w:t></w:r></w:sdtContent></w:sdt>",
            "ruby" => "<w:r><w:ruby><w:rubyPr/><w:rt/><w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r>",
            _ => "<w:br/>"
        };
        foreach (string field in new[] { "STYLEREF 1", "PAGE" }) {
            using WordDocument document = Load("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>1</w:t></w:r></w:p>",
                "<w:p>" + FieldRuns(field, "STORED") + "<w:r><w:t xml:space=\"preserve\"> </w:t></w:r>" + neighbor + "<w:r><w:t xml:space=\"preserve\"> END</w:t></w:r></w:p>");
            document.Properties.Title = "TITLE";
            using PdfPigDocument pdf = Export(document);
            var words = pdf.GetPage(1).GetWords().Take(expected.Length > 0 ? 3 : 2).ToList();
            Assert.Equal(expected.Length > 0 ? new[] { "1", expected, "END" } : new[] { "1", "END" }, words.Select(word => word.Text));
            Assert.Equal(content == "break", words[0].Letters[0].StartBaseLine.Y - words[words.Count - 1].Letters[0].StartBaseLine.Y > 5D);
        }
    }

    // A header field shows the heading as the page does, without the code of its fields and the text that was moved away.
    [Fact]
    public void SaveAsPdf_HeaderFieldShowsOnlyTheVisibleTextOfAHeading() {
        string condition = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF </w:instrText></w:r>" + FieldRuns("QUOTE INNER", "INNER") +
            "<w:r><w:instrText xml:space=\"preserve\"> = 1 YES NO </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>NO</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        using WordDocument document = Load("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t xml:space=\"preserve\">PRE </w:t></w:r>" + condition +
            "<w:moveFrom w:id=\"1\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\"><w:r><w:t>MOVED</w:t></w:r></w:moveFrom><w:r><w:t xml:space=\"preserve\"> END</w:t></w:r></w:p>",
            "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "</w:p>");
        using PdfPigDocument pdf = Export(document, markup: WordPdfMarkupView.Final);
        Assert.Equal("PRE NO END PRE NO END", string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text)));
    }

    // Word shows the state of a form field in a heading, and nothing for it in a header field that repeats the heading.
    [Theory]
    [InlineData("FORMDROPDOWN", "<w:ddList><w:result w:val=\"1\"/><w:listEntry w:val=\"FIRST\"/><w:listEntry w:val=\"SECOND\"/></w:ddList>", "PRE END PRE SECOND")]
    [InlineData("FORMCHECKBOX", "<w:checkBox><w:sizeAuto/><w:default w:val=\"1\"/></w:checkBox>", "PRE END PRE")]
    public void SaveAsPdf_HeaderFieldLeavesOutTheStateOfAFormField(string code, string state, string expected) {
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t xml:space=\"preserve\">PRE </w:t></w:r>" + FormField(code, state, "<w:t>STORED</w:t>") +
            "<w:r><w:t xml:space=\"preserve\"> END</w:t></w:r></w:p>", "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "</w:p>");
        Assert.StartsWith(expected, string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text)), StringComparison.Ordinal);
    }

    // The heading that a header field shows is text, also where it looks like a placeholder for a page number.
    [Fact]
    public void SaveAsPdf_HeaderFieldShowsAHeadingWithBracesAsItIsWritten() {
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>USE {page} LABELS</w:t></w:r></w:p>",
            "<w:p>" + FieldRuns("STYLEREF 1", "STORED") + "<w:r><w:t xml:space=\"preserve\"> ON </w:t></w:r>" + FieldRuns("PAGE", "7") + "</w:p>");
        Assert.Equal("USE {page} LABELS ON 1", string.Join(" ", pdf.GetPage(1).GetWords().Take(5).Select(word => word.Text)));
    }

    // A page reference shows where its bookmark stands in the PDF, in the body and in a table, whatever number it stores and also
    // between text of the same formatting.
    [Theory]
    [InlineData("PAGEREF target \\h", "12")]
    [InlineData("PAGEREF target \\* roman", "xii")]
    [InlineData("PAGEREF missing \\h", "STORED")]
    [InlineData("PAGEREF target \\* alphabetic", "l")]
    [InlineData("PAGEREF target \\* ALPHABETIC \\* MERGEFORMAT", "L")]
    [InlineData("PAGEREF target \\* CardText", "twelve")]
    public void SaveAsPdf_PageReferenceShowsThePageOfItsBookmark(string field, string expected) {
        string reference = "<w:p><w:r><w:t xml:space=\"preserve\">SEE </w:t></w:r>" + FieldRuns(field, "STORED") + "<w:r><w:t xml:space=\"preserve\"> END</w:t></w:r></w:p>";
        using PdfPigDocument pdf = Render(reference + Table(200D, Row(Cell(200D, reference))) +
            string.Concat(Enumerable.Range(2, 11).Select(page => "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>" +
                (page == 12 ? "<w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/>" : "") + "<w:r><w:t>TEXT</w:t></w:r></w:p>")));
        Assert.Equal(12, pdf.NumberOfPages);
        Assert.Equal(new[] { "SEE", expected, "END", "SEE", expected, "END" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // The number takes the place of the whole result, whatever that holds and however it is stored. A text box has fields of its own.
    [Theory]
    [InlineData("", "<w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r><w:r><w:t>9</w:t></w:r>")]
    [InlineData("", "<w:r><w:t>1</w:t><w:noBreakHyphen/><w:t>9</w:t></w:r>")]
    [InlineData("", "<w:r><w:t>1</w:t></w:r><w:fldSimple w:instr=\"PAGEREF target\"><w:r><w:t>9</w:t></w:r></w:fldSimple>")]
    [InlineData("", "<w:hyperlink w:anchor=\"target\"><w:r><w:t>9</w:t></w:r></w:hyperlink>")]
    [InlineData("", "<w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:zz=\"urn:unknown\"><mc:Choice Requires=\"zz\"><w:t>8</w:t></mc:Choice><mc:Fallback><w:t>1</w:t><w:t>9</w:t></mc:Fallback></mc:AlternateContent></w:r>")]
    [InlineData("<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:200pt;margin-top:0;width:80pt;height:30pt;z-index:1\"><v:textbox><w:txbxContent>" +
        "<w:p><w:r><w:t>BOX</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>", "<w:r><w:t>9</w:t></w:r>")]
    public void SaveAsPdf_PageReferenceReplacesItsWholeResult(string code, string result) {
        static string Mark(string type) => "<w:r><w:fldChar w:fldCharType=\"" + type + "\"/></w:r>";
        foreach (string field in new[] {
            Mark("begin") + code + "<w:r><w:instrText xml:space=\"preserve\"> PAGEREF target </w:instrText></w:r>" + Mark("separate") + result + Mark("end"),
            "<w:fldSimple w:instr=\"PAGEREF target\">" + result + "</w:fldSimple>"
        }) {
            using PdfPigDocument pdf = Render("<w:p><w:r><w:t xml:space=\"preserve\">SEE </w:t></w:r>" + field + "<w:r><w:t xml:space=\"preserve\"> END</w:t></w:r></w:p>" +
                "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/><w:r><w:t>TEXT</w:t></w:r></w:p>");
            Assert.Equal(new[] { "SEE", "2", "END" }, pdf.GetPage(1).GetWords().Select(word => word.Text).Where(word => word != "BOX"));
        }
    }

    // Of alternatives around runs or a field only the selected one is drawn.
    [Fact]
    public void SaveAsPdf_AlternativeAroundRunsIsDrawn() {
        string paragraph = "<w:p><w:r><w:t xml:space=\"preserve\">A </w:t></w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:zz=\"urn:unknown\"><mc:Choice Requires=\"zz\"><w:r><w:t>OTHER</w:t></w:r></mc:Choice>" +
            "<mc:Fallback><w:r><w:t xml:space=\"preserve\">DRAWN </w:t></w:r>" + FieldRuns("PAGE", "9") + "</mc:Fallback></mc:AlternateContent><w:r><w:t xml:space=\"preserve\"> E</w:t></w:r></w:p>";
        using PdfPigDocument pdf = Render(paragraph.Replace(" PAGE ", " QUOTE 9 ") + Table(200D, Row(Cell(200D, paragraph.Replace(" PAGE ", " QUOTE 9 ")))) + "<w:p/>", paragraph);
        Assert.Equal("A DRAWN 1 E A DRAWN 9 E A DRAWN 9 E", string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text)));
    }

    // A page reference in a tracked change shows the page of its bookmark too. A deleted one, or one that was moved away, keeps the number it had.
    [Theory]
    [InlineData("ins", "2")]
    [InlineData("moveTo", "2")]
    [InlineData("del", "9")]
    [InlineData("moveFrom", "9")]
    public void SaveAsPdf_PageReferenceInATrackedChangeShowsThePageOfItsBookmark(string change, string expected) {
        string field = FieldRuns("PAGEREF target \\h", "9");
        if (change == "del") field = field.Replace("w:t>", "w:delText>").Replace("w:instrText", "w:delInstrText");
        using WordDocument document = Load("<w:p><w:r><w:t xml:space=\"preserve\">SEE </w:t></w:r><w:" + change + " w:id=\"5\" w:author=\"Reviewer\" w:date=\"2026-12-03T21:09:00Z\">" + field + "</w:" + change + "></w:p>" +
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/><w:r><w:t>TEXT</w:t></w:r></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, Markup = WordPdfMarkupView.Inline })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "SEE", expected }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // A page reference in capitals keeps them when its page changes, however the stored number is written.
    [Theory]
    [InlineData("caps", "ix")]
    [InlineData("caps", "IX")]
    [InlineData("smallCaps", "ix")]
    public void SaveAsPdf_PageReferenceInCapitalsKeepsThem(string capitals, string stored) {
        string properties = $"<w:r><w:rPr><w:{capitals}/></w:rPr>";
        string reference = "<w:p>" + FieldRuns("PAGEREF target \\* roman", stored).Replace("<w:r>", properties) + "</w:p>";
        using PdfPigDocument pdf = Render(reference + Table(200D, Row(Cell(200D, reference))) +
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/><w:r><w:t>TEXT</w:t></w:r></w:p>");
        Assert.Equal(new[] { "II", "II" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // A bookmark after the last text of a paragraph stands where that text ends.
    [Fact]
    public void SaveAsPdf_PageReferenceShowsThePageOnWhichTheTextBeforeItsBookmarkEnds() {
        using PdfPigDocument pdf = Render("<w:p>" + FieldRuns("PAGEREF target", "9") + "</w:p><w:p><w:r><w:t>" + string.Join(" ", Enumerable.Repeat("LONG", 1200)) +
            "</w:t></w:r><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/></w:p>");
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal("2", pdf.GetPage(1).GetWords().First().Text);
    }

    // Text can share the run of a page reference's result. It stays beside the number, which is brought up to date, also where the
    // text is raised or fitted to its cell.
    [Theory]
    [InlineData("", "")]
    [InlineData("<w:vertAlign w:val=\"superscript\"/>", "")]
    [InlineData("", "<w:tcFitText/>")]
    public void SaveAsPdf_PageReferenceKeepsTheTextThatSharesARunWithItsResult(string format, string cell) {
        string reference = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/><w:instrText xml:space=\"preserve\"> PAGEREF target </w:instrText><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:r><w:rPr>" + format + "</w:rPr><w:t>9</w:t><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> SUFFIX</w:t></w:r></w:p>";
        using PdfPigDocument pdf = Render(reference + Table(200D, Row(Cell(200D, reference, cell))) +
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/><w:r><w:t>TEXT</w:t></w:r></w:p>");
        Assert.Equal("2SUFFIX2SUFFIX", string.Concat(pdf.GetPage(1).GetWords().Select(word => word.Text)));
    }

    // The picture reaches from 61 to 121 points, over the second line of 20 points. Up to Word 2010 layout, lines that stay together
    // start at the top of a picture that would cut into them; when the picture ends before them, they go down below it.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, true, 1, 5D)]
    [InlineData(WordCompatibilityMode.Word2010, true, 200, 65D)]
    [InlineData(WordCompatibilityMode.Word2010, false, 200, 0D)]
    [InlineData(WordCompatibilityMode.Word2013, true, 200, 0D)]
    public void SaveAsPdf_KeptLinesOfOlderDocumentsStandBesideAPictureTogether(WordCompatibilityMode mode, bool keep, int words, double moved) {
        string text = Exact("START " + string.Join(" ", Enumerable.Repeat("word", words)), 20D, keep ? "<w:keepLines/>" : "");
        using PdfPigDocument plain = RenderIn(mode, Exact("ANCHOR", 20D) + text);
        using PdfPigDocument pdf = RenderIn(mode,
            Exact("ANCHOR", 20D, content: "<w:r>" + AnchoredPicture(150D, 60D, 0D, 25D, WrapSquare, 0) + "</w:r>") + text);
        Assert.Equal(moved, Baseline(plain, "START") - Baseline(pdf, "START"), 1);
    }

    // A picture that floats in a cell of the header stands 10 points right of the cell's text and 5 below its top, whatever holds it.
    [Theory]
    [InlineData("drawing")]
    [InlineData("pict")]
    [InlineData("object")]
    public void SaveAsPdf_PictureFloatsInACellOfTheHeader(string holder) {
        string picture = holder != "drawing"
            ? "<w:" + holder + "><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" style=\"position:absolute;margin-left:10pt;margin-top:5pt;width:40pt;height:30pt;z-index:1;" +
                "mso-position-horizontal-relative:text;mso-position-vertical-relative:text\"><v:imagedata r:id=\"{image}\" gain=\"105703f\"/></v:shape></w:" + holder + ">"
            : AnchoredPicture(40D, 30D, 10D, 5D, "<wp:wrapNone/>", 0, "column");
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240),
            Table(300D, Row(Cell(300D, Exact("HEAD", 20D) + Exact("ANCHOR", 20D, content: "<w:r>" + picture + "</w:r>")))) + Exact("END", 20D));
        var page = pdf.GetPage(1);
        var box = Assert.Single(page.GetImages()).BoundingBox;
        Assert.Equal(10D, box.Left - Assert.Single(page.GetWords(), word => word.Text == "ANCHOR").Letters[0].StartBaseLine.X, 1);
        // The header starts at 20 points and the anchor's line 20 points below that.
        Assert.Equal(45D, page.Height - box.Top, 1);
        Assert.Equal(40D, Baseline(pdf, "HEAD") - Baseline(pdf, "END"), 1);
    }

    // The compatibility option draws the rule under the spaces that end a paragraph or stand before a line break.
    [Theory]
    [InlineData("", true)]
    [InlineData("", false)]
    [InlineData("<w:br/>", true)]
    [InlineData("<w:br/>", false)]
    public void SaveAsPdf_UnderlineCoversEndingSpacesOnlyWithTheCompatibilityOption(string after, bool option) {
        using WordDocument document = Load("<w:p><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t xml:space=\"preserve\">TEXT          </w:t>" + after + "</w:r></w:p>");
        WordPartXml.EditSettings(document, settings => {
            W.Compatibility compatibility = settings.GetFirstChild<W.Compatibility>() ?? settings.AppendChild(new W.Compatibility());
            if (option) compatibility.PrependChild(new W.UnderlineTrailingSpaces());
        });
        using PdfPigDocument pdf = Export(document);
        var page = pdf.GetPage(1);
        double end = Assert.Single(page.GetWords()).BoundingBox.Right;
        double rule = page.Paths.Select(path => path.GetBoundingRectangle()).Where(box => box != null).Max(box => box!.Value.Right);
        if (option) Assert.InRange(rule - end, 15D, 60D);
        else Assert.InRange(rule - end, -1D, 1D);
    }

    // In a right-to-left paragraph the spaces at the end of a line are left of its text, up to the margin.
    [Theory]
    [InlineData("", 5, true)]
    [InlineData("", 5, false)]
    [InlineData("<w:jc w:val=\"center\"/>", 5, true)]
    [InlineData("", 100, true)]
    public void SaveAsPdf_UnderlineCoversTheEndingSpacesOfRightToLeftText(string alignment, int spaces, bool option) {
        const double advance = 10D;
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Hebrew Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, blankSpace: true, ' ', '\u05D0', '\u05D1')));
        using WordDocument document = Load("<w:p><w:pPr><w:bidi/>" + alignment + "</w:pPr><w:r><w:rPr><w:rFonts w:ascii=\"Hebrew Face\" w:hAnsi=\"Hebrew Face\" w:cs=\"Hebrew Face\"/><w:szCs w:val=\"40\"/><w:u w:val=\"single\"/><w:rtl/></w:rPr><w:t xml:space=\"preserve\">\u05D0\u05D1 \u05D0\u05D1" +
            new string(' ', spaces) + "</w:t></w:r></w:p>");
        if (option) WordPartXml.EditSettings(document, settings => (settings.GetFirstChild<W.Compatibility>() ?? settings.AppendChild(new W.Compatibility())).PrependChild(new W.UnderlineTrailingSpaces()));
        using PdfPigDocument pdf = Export(document, options);
        var page = pdf.GetPage(1);
        var letters = page.Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        double left = letters.Min(letter => Math.Min(letter.StartBaseLine.X, letter.EndBaseLine.X)), right = letters.Max(letter => Math.Max(letter.StartBaseLine.X, letter.EndBaseLine.X));
        var rules = page.Paths.Select(path => path.GetBoundingRectangle()).Where(box => box != null).Select(box => box!.Value).ToList();
        Assert.Equal(right, rules.Max(rule => rule.Right), 0.5D);
        Assert.Equal(option ? Math.Max(Margin, left - spaces * advance) : left, rules.Min(rule => rule.Left), 0.5D);
    }

    // Only some of the spaces a line leaves behind are underlined. The rule stays under those.
    [Fact]
    public void SaveAsPdf_UnderlinedSpacesAtTheEndOfALineKeepTheirDistanceToTheText() {
        const string Spaces = "<w:t xml:space=\"preserve\">          </w:t>";
        using WordDocument document = Load("<w:p><w:r><w:t>TEXT</w:t></w:r><w:r>" + Spaces + "</w:r><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr>" + Spaces +
            "</w:r><w:r><w:t>" + new string('W', 45) + "</w:t></w:r></w:p>");
        WordPartXml.EditSettings(document, settings => (settings.GetFirstChild<W.Compatibility>() ?? settings.AppendChild(new W.Compatibility())).PrependChild(new W.UnderlineTrailingSpaces()));
        using PdfPigDocument pdf = Export(document);
        var page = pdf.GetPage(1);
        double end = page.GetWords().First(word => word.Text == "TEXT").BoundingBox.Right;
        var rule = Assert.Single(page.Paths.Select(path => path.GetBoundingRectangle()).Where(box => box != null))!.Value;
        Assert.Equal(rule.Width, rule.Left - end, 1.5D);
    }

    // The spaces come after a tab, and a line break or a picture without room on the line ends it.
    [Theory]
    [InlineData("<w:br/>")]
    [InlineData("{picture}")]
    public void SaveAsPdf_UnderlinedSpacesAfterATabKeepTheirRuleAtTheEndOfALine(string end) {
        using WordDocument document = Load("<w:p><w:r><w:t>TEXT</w:t></w:r><w:r><w:tab/></w:r><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t xml:space=\"preserve\">          </w:t></w:r><w:r>" +
            end.Replace("{picture}", InlinePicture(500D)) + "</w:r></w:p>");
        WordPartXml.EditSettings(document, settings => (settings.GetFirstChild<W.Compatibility>() ?? settings.AppendChild(new W.Compatibility())).PrependChild(new W.UnderlineTrailingSpaces()));
        using PdfPigDocument pdf = Export(document);
        var page = pdf.GetPage(1);
        var text = page.GetWords().First(word => word.Text == "TEXT");
        var rule = Assert.Single(page.Paths.Select(path => path.GetBoundingRectangle()).Where(box => box != null))!.Value;
        Assert.InRange(rule.Bottom, text.Letters[0].StartBaseLine.Y - 5D, text.Letters[0].StartBaseLine.Y);
        Assert.Equal(Margin + 36D, rule.Left, 1D);
        Assert.InRange(rule.Width, 15D, 60D);
    }

    // Word draws the state of a form field, whatever result the field stores.
    [Theory]
    [InlineData("<w:result w:val=\"1\"/>", "<w:t>STORED</w:t>", "SECOND")]
    [InlineData("<w:default w:val=\"2\"/>", "<w:rPr><w:vanish/></w:rPr><w:t>STORED</w:t>", "THIRD")]
    [InlineData("", "<w:noBreakHyphen/>", "FIRST")]
    [InlineData("", "<w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" style=\"width:20pt;height:20pt\"><v:imagedata r:id=\"{image}\"/></v:shape></w:pict>", "FIRST")]
    [InlineData("", "</w:r><w:del w:id=\"1\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\"><w:r><w:delText>STORED</w:delText></w:r></w:del><w:r>", "FIRST")]
    public void SaveAsPdf_DropDownFieldShowsItsSelectedEntry(string selection, string stored, string expected) {
        using PdfPigDocument pdf = Render("<w:p><w:r><w:t xml:space=\"preserve\">BEFORE </w:t></w:r>" + FormField("FORMDROPDOWN", "<w:ddList>" + selection +
            "<w:listEntry w:val=\"FIRST\"/><w:listEntry w:val=\"SECOND\"/><w:listEntry w:val=\"THIRD\"/></w:ddList>", stored) + "<w:r><w:t xml:space=\"preserve\"> AFTER</w:t></w:r></w:p>");
        Assert.Equal(new[] { "BEFORE", expected, "AFTER" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
        Assert.Equal(0, pdf.GetPage(1).NumberOfImages);
    }

    // Without markup, field marks that a tracked change removed do not take part.
    [Fact]
    public void SaveAsPdf_DropDownFieldIgnoresDeletedFieldMarksInItsResult() {
        using WordDocument document = Load("<w:p>" + FormField("FORMDROPDOWN", "<w:ddList><w:listEntry w:val=\"FIRST\"/></w:ddList>",
            "<w:t>STORED</w:t></w:r><w:del w:id=\"1\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r></w:del><w:r>") + "</w:p>");
        using PdfPigDocument pdf = Export(document, markup: WordPdfMarkupView.Final);
        Assert.Equal("FIRST", pdf.GetPage(1).Text.Trim());
    }

    // The state of a form field that a tracked change added or removed has the color of its author, like other text.
    [Theory]
    [InlineData("ins")]
    [InlineData("del")]
    public void SaveAsPdf_DropDownFieldInATrackedChangeShowsItsMarkup(string change) {
        using WordDocument document = Load("<w:p><w:" + change + " w:id=\"1\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\">" +
            FormField("FORMDROPDOWN", "<w:ddList><w:listEntry w:val=\"FIRST\"/></w:ddList>", "<w:t>STORED</w:t>") + "</w:" + change + "></w:p><w:p><w:r><w:t>PLAIN</w:t></w:r></w:p>");
        using PdfPigDocument pdf = Export(document, markup: WordPdfMarkupView.Inline);
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.Equal(new[] { "FIRST", "PLAIN" }, words.Select(word => word.Text));
        Assert.All(words[0].Letters, letter => Assert.NotEqual(words[1].Letters[0].Color.ToRGBValues(), letter.Color.ToRGBValues()));
    }

    // A hyphen that keeps its words together sizes its line as a letter does, also beside a drawing.
    [Fact]
    public void SaveAsPdf_NoBreakHyphenBesideADrawingIsTextOfItsLine() {
        double After(string text) {
            using PdfPigDocument pdf = Render("<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/><w:rPr><w:sz w:val=\"80\"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val=\"16\"/></w:rPr>" +
                AnchoredShape("rect", 20D, 4D) + text + "</w:r></w:p>" + Exact("AFTER", 20D));
            return Baseline(pdf, "AFTER");
        }
        Assert.Equal(After("<w:t>-</w:t>"), After("<w:noBreakHyphen/>"), 1);
    }

    [Fact]
    public void SaveAsPdf_CheckBoxFieldIgnoresAStoredResult() {
        using PdfPigDocument pdf = Render("<w:p>" + FormField("FORMCHECKBOX", "<w:checkBox><w:sizeAuto/><w:default w:val=\"1\"/></w:checkBox>", "<w:t>STORED</w:t>") +
            "<w:r><w:t>AFTER</w:t></w:r></w:p>");
        Assert.DoesNotContain("STORED", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.InRange(pdf.GetPage(1).Letters.Single(letter => letter.Value == "F").StartBaseLine.X, Margin + 15D, Margin + 30D);
    }

    // The marks of a form field can share a run with the text around the field or with the marks of another one.
    [Theory]
    [InlineData("</w:r><w:r>")]
    [InlineData("")]
    public void SaveAsPdf_FormFieldKeepsTheTextThatSharesARunWithItsMarks(string split) {
        string field = "<w:fldChar w:fldCharType=\"begin\"><w:ffData><w:enabled/><w:ddList><w:listEntry w:val=\"FIRST\"/></w:ddList></w:ffData></w:fldChar>" +
            split + "<w:instrText xml:space=\"preserve\"> FORMDROPDOWN </w:instrText><w:fldChar w:fldCharType=\"separate\"/>" + split + "<w:t>STORED</w:t>" + split + "<w:fldChar w:fldCharType=\"end\"/>";
        using PdfPigDocument pdf = Render("<w:p><w:r><w:t xml:space=\"preserve\">BEFORE </w:t>" + field + "<w:t xml:space=\"preserve\"> BETWEEN </w:t>" + field + field +
            "<w:t xml:space=\"preserve\"> AFTER</w:t></w:r></w:p>");
        Assert.Equal(new[] { "BEFORE", "FIRST", "BETWEEN", "FIRSTFIRST", "AFTER" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    private static string FormField(string code, string state, string stored) => "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:enabled/>" + state + "</w:ffData></w:fldChar></w:r>" +
        "<w:r><w:instrText xml:space=\"preserve\"> " + code + " </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r>" + stored +
        "</w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    // The line keeps the room below a small lowered picture and above a small raised one, whichever way its text moves.
    [Theory]
    [InlineData(10, -4, 2D)]
    [InlineData(-20, 4, 2D)]
    public void SaveAsPdf_PictureBesideRaisedOrLoweredTextStaysInItsLine(int text, int picture, double room) {
        double Height(int position) {
            using PdfPigDocument pdf = Render(Line("", "BEFORE") + "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" +
                "<w:r><w:rPr><w:position w:val=\"" + position + "\"/></w:rPr><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" " +
                "style=\"width:6pt;height:4pt\"><v:imagedata r:id=\"{image}\"/></v:shape></w:pict></w:r><w:r><w:rPr><w:position w:val=\"" + text + "\"/></w:rPr><w:t>TEXT</w:t></w:r></w:p>" + Line("", "AFTER"));
            return Baseline(pdf, "BEFORE") - Baseline(pdf, "AFTER");
        }
        Assert.Equal(room, Height(picture) - Height(0), 1);
    }

    // A picture in a line of text stands on the raised or lowered baseline of its run, and the line makes room for it on that side.
    [Theory]
    [InlineData(0, 0D)]
    [InlineData(12, 6D)]
    [InlineData(-40, -20D)]
    public void SaveAsPdf_PictureInALineFollowsThePositionOfItsRun(int position, double raised) {
        static string Content(int position) => Line("", "BEFORE") + "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:t>TEXT</w:t></w:r>" +
            "<w:r><w:rPr><w:position w:val=\"" + position + "\"/></w:rPr><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" " +
            "style=\"width:30pt;height:40pt\"><v:imagedata r:id=\"{image}\"/></v:shape></w:pict></w:r></w:p>" + Line("", "AFTER");
        using PdfPigDocument plain = Render(Content(0));
        using PdfPigDocument pdf = Render(Content(position));
        Assert.Equal(raised, Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Bottom - Baseline(pdf, "TEXT"), 1);
        Assert.Equal(Baseline(plain, "BEFORE") - Baseline(plain, "TEXT") + raised, Baseline(pdf, "BEFORE") - Baseline(pdf, "TEXT"), 1);
        if (raised < 0D) Assert.InRange(Baseline(pdf, "TEXT") - Baseline(pdf, "AFTER"), 20D + 5D, 20D + 15D);
    }

    // At one and a half lines the text asks for 21 points. The larger symbol asks for less, because the line box of its font is only 0.9 em.
    [Theory]
    [InlineData("Symbol", 0xF061, 0x03B1)]
    [InlineData("Wingdings", 0xF0A7, 0x25AA)]
    public void SaveAsPdf_LargerSymbolOfALowerFontBringsItsOwnLineBox(string font, int code, int character) {
        static byte[] Font(short ascent, short descent, params int[] characters) => ManagedTextShapingTestAssets.CreateFontWithLayoutMetrics(1000, ascent, (short)-descent,
            (ushort)ascent, (ushort)descent, characters.ToDictionary(value => value, _ => (ushort)600));
        static string Line(string text, string symbol = "") => "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"360\" w:lineRule=\"auto\"/></w:pPr>" +
            Run(20, "<w:t>" + text + "</w:t>") + symbol + "</w:p>";
        static string Run(int size, string content) =>
            $"<w:r><w:rPr><w:rFonts w:ascii=\"Tall Face\" w:hAnsi=\"Tall Face\"/><w:sz w:val=\"{size}\"/></w:rPr>{content}</w:r>";
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Tall Face", Font(1000, 400, 'A', 'B', 'C')));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(font, Font(700, 200, code, character)));
        using WordDocument document = Load(Line("A") + Line("B", Run(28, $"<w:sym w:font=\"{font}\" w:char=\"{code:X4}\"/>")) + Line("C"));
        using PdfPigDocument pdf = Export(document, options);
        Assert.Equal(42D, Baseline(pdf, "A") - Baseline(pdf, "C"), 0);
    }

    // A run that names only an hAnsi font draws its ASCII letters with the ascii font of its style.
    [Fact]
    public void SaveAsPdf_RunNamingOnlyAnHAnsiFontKeepsTheAsciiFontOfItsStyle() {
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Wide Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, 'A', 0xE9)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Thin Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, 'A', 0xE9)));
        using WordDocument document = Load("<w:p><w:pPr><w:pStyle w:val=\"WideText\"/></w:pPr><w:r><w:rPr><w:rFonts w:hAnsi=\"Thin Face\"/></w:rPr><w:t>A\u00E9</w:t></w:r></w:p>",
            styles: "<w:style w:type=\"paragraph\" w:styleId=\"WideText\"><w:name w:val=\"Wide Text\"/><w:rPr><w:rFonts w:ascii=\"Wide Face\" w:hAnsi=\"Wide Face\"/><w:sz w:val=\"40\"/></w:rPr></w:style>");
        using PdfPigDocument pdf = Export(document, options);
        Assert.Equal(20D, pdf.GetPage(1).Letters.First(letter => letter.Value == "A").Width, 1);
        Assert.Equal(10D, pdf.GetPage(1).Letters.First(letter => letter.Value == "\u00E9").Width, 1);
    }

    // Paragraphs with the same frame share it, and a page break in one of them does not end the frame.
    [Fact]
    public void SaveAsPdf_PageBreakLeavesAParagraphInItsBorderGroup() {
        static string Framed(string text, string ending) => "<w:p><w:pPr><w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"6\"/><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"6\"/></w:pBdr>" +
            $"<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"300\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>{text}</w:t>{ending}</w:r></w:p>";
        using PdfPigDocument pdf = Render(Framed("AAA", string.Empty) + Framed("BBB", "<w:br w:type=\"page\"/><w:t>CCC</w:t>") + Framed("DDD", string.Empty));
        Assert.Equal(15D, Baseline(pdf, "AAA") - Baseline(pdf, "BBB"), 1);
        Assert.Equal(15D, Baseline(pdf.GetPage(2), "CCC") - Baseline(pdf.GetPage(2), "DDD"), 1);
    }

    // The box of a paragraph that ends in two page breaks stays open on its first page and ends around the empty line of the second.
    [Fact]
    public void SaveAsPdf_BoxOfAParagraphThatEndsInPageBreaksIsClosedOnTheLastOne() {
        using PdfPigDocument pdf = Render(Boxed("<w:r><w:t>BBB</w:t><w:br w:type=\"page\"/><w:br w:type=\"page\"/></w:r>") + Line("", "CCC"));
        Assert.Equal(3, pdf.NumberOfPages);
        Assert.Equal(new[] { 1, 1 }, new[] { 1, 2 }.Select(page => HorizontalRules(pdf.GetPage(page))));
    }

    // A page break that starts its paragraph has no box around it; the box starts with the text on the next page.
    [Fact]
    public void SaveAsPdf_PageBreakAtTheStartOfABoxedParagraphStandsOutsideItsBox() {
        using WordDocument document = Load(Line("", "AAA") + Boxed("<w:r><w:br w:type=\"page\"/><w:t>BBB</w:t></w:r>"));
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2013;
        using PdfPigDocument pdf = Export(document);
        Assert.Equal(new[] { 0, 2 }, new[] { 1, 2 }.Select(page => HorizontalRules(pdf.GetPage(page))));
    }

    private static string Boxed(string runs) => "<w:p><w:pPr><w:pBdr>" + string.Concat(new[] { "top", "left", "bottom", "right" }.Select(side =>
        $"<w:{side} w:val=\"single\" w:sz=\"8\" w:space=\"4\"/>")) + "</w:pBdr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>" + runs + "</w:p>";

    private static int HorizontalRules(UglyToad.PdfPig.Content.Page page) => page.Paths.Select(path => path.GetBoundingRectangle())
        .Count(bounds => bounds is { Width: > 100D, Height: < 2D });

    // A joiner makes one emoji of several characters. When editing split it into two runs, its font is that of the first one. A link
    // on the runs covers all of their text.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_EmojiSplitIntoRunsKeepsTheFontOfItsFirstCharacter(bool linked) {
        static string Letter(string font, string text) => $"<w:r><w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\" w:eastAsia=\"{font}\" w:cs=\"{font}\"/><w:sz w:val=\"40\"/></w:rPr><w:t>{text}</w:t></w:r>";
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Emoji Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, blankSpace: true, ' ', 0x1F9B8, 0x200D, 0x2642, 0xFE0F)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Text Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, blankSpace: true, ' ', 'A', 0x200D, 0x2642, 0xFE0F)));
        string runs = Letter("Emoji Face", "\U0001F9B8") + Letter("Text Face", "\u200D\u2642\uFE0FA");
        using WordDocument document = Load("<w:p><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/>" +
            (linked ? "<w:hyperlink w:anchor=\"target\">" + runs + "</w:hyperlink>" : runs) + "</w:p>");
        using PdfPigDocument pdf = Export(document, options);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(20D, letters.First(letter => letter.Value.Contains('\u2642')).Width, 1);
        Assert.Equal(10D, letters.First(letter => letter.Value == "A").Width, 1);
        var links = pdf.GetPage(1).GetAnnotations().Where(annotation => annotation.Type == UglyToad.PdfPig.Annotations.AnnotationType.Link).ToList();
        Assert.Equal(linked ? letters.First(letter => letter.Value == "A").EndBaseLine.X - letters[0].StartBaseLine.X : 0D, links.Sum(link => link.Rectangle.Width), 1);
    }

    // The font of the first run holds for the whole emoji, wherever editing split it. Word draws the parts one by one where a run has
    // another size, style or color.
    [Theory]
    [InlineData("", 1, "\U0001F9B8", "\u200D\u2642", "\u200D\u2640A")]
    [InlineData("", 1, "\U0001F9B8", "\u200D", "\u2642", "\u200D\u2640A")]
    [InlineData("", 1, "\U0001F9B8\u200D", "\u2642\u200D\u2640A")]
    [InlineData("<w:b/>", 0, "\U0001F9B8", "\u200D\u2642\u200D\u2640A")]
    [InlineData("<w:i/>", 0, "\U0001F9B8", "\u200D\u2642\u200D\u2640A")]
    [InlineData("<w:color w:val=\"FF0000\"/>", 0, "\U0001F9B8", "\u200D\u2642\u200D\u2640A")]
    public void SaveAsPdf_EmojiSplitIntoManyRunsKeepsOneFont(string format, int joined, params string[] parts) {
        static string Letter(string font, string text, string format) => $"<w:r><w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\" w:eastAsia=\"{font}\" w:cs=\"{font}\"/>{format}<w:sz w:val=\"40\"/></w:rPr><w:t>{text}</w:t></w:r>";
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Emoji Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, blankSpace: true, ' ', 0x1F9B8, 0x200D, 0x2640, 0x2642)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Text Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, blankSpace: true, ' ', 'A', 0x200D, 0x2640, 0x2642)));
        using WordDocument document = Load("<w:p>" + string.Concat(parts.Select((part, index) => Letter(index == 0 ? "Emoji Face" : "Text Face", part, index == 0 ? "" : format))) + "</w:p>");
        using PdfPigDocument pdf = Export(document, options);
        Assert.All(new[] { '\u2640', '\u2642' }, part => Assert.Equal(joined == 1 ? 20D : 10D, pdf.GetPage(1).Letters.First(letter => letter.Value.Contains(part)).Width, 1));
        Assert.Equal(10D, pdf.GetPage(1).Letters.Single(letter => letter.Value == "A").Width, 1);
    }

    // A joiner before anything but an emoji takes no letter to the font before it.
    [Fact]
    public void SaveAsPdf_JoinerBeforeALetterLeavesTheLetterItsFont() {
        static string Letter(string font, string text) => $"<w:r><w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\" w:eastAsia=\"{font}\" w:cs=\"{font}\"/><w:sz w:val=\"40\"/></w:rPr><w:t>{text}</w:t></w:r>";
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Emoji Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, blankSpace: true, ' ', 'A', 0x1F9B8, 0x200D)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Text Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, blankSpace: true, ' ', 'A', 0x200D)));
        using WordDocument document = Load("<w:p>" + Letter("Emoji Face", "\U0001F9B8") + Letter("Text Face", "\u200DAA") + "</w:p>");
        using PdfPigDocument pdf = Export(document, options);
        Assert.Equal(new[] { 10D, 10D }, pdf.GetPage(1).Letters.Where(letter => letter.Value.Contains('A')).Select(letter => Math.Round(letter.Width, 1)));
    }

    // A numbering level can take the font of its label from the theme, whatever font the text of the paragraph has.
    [Fact]
    public void ListLabelsUseTheThemeFontOfTheirLevel() {
        using WordDocument document = WordDocument.Create();
        document.Theme.MinorFont = "Wide Face";
        WordList list = document.AddList(WordListStyle.Numbered);
        list.AddItem("A").EditRun(run => run.RunProperties = new W.RunProperties(new W.RunFonts { Ascii = "Thin Face", HighAnsi = "Thin Face" }, new W.FontSize { Val = "40" }));
        WordPartXml.EditNumbering(document, numbering => {
            foreach (W.Level level in numbering.Descendants<W.Level>()) level.NumberingSymbolRunProperties = new W.NumberingSymbolRunProperties(
                new W.RunFonts { AsciiTheme = W.ThemeFontValues.MinorHighAnsi, HighAnsiTheme = W.ThemeFontValues.MinorHighAnsi }, new W.FontSize { Val = "40" });
        });
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Wide Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, 'A', '1', '.')));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Thin Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, 'A', '1', '.')));
        using PdfPigDocument pdf = Export(document, options);
        Assert.Equal(20D, pdf.GetPage(1).Letters.First(letter => letter.Value == "1").Width, 1);
        Assert.Equal(10D, pdf.GetPage(1).Letters.First(letter => letter.Value == "A").Width, 1);
    }

    // A number takes the ASCII font of its level and a bullet the high-ANSI one, each of them from the theme or by name.
    [Theory]
    [InlineData("w:ascii=\"Wide Face\" w:hAnsiTheme=\"minorHAnsi\"", 20D, 10D)]
    [InlineData("w:asciiTheme=\"minorHAnsi\" w:hAnsi=\"Wide Face\"", 10D, 20D)]
    public void ListLabelsTakeTheFontOfTheirKindOfText(string fonts, double number, double bullet) {
        using WordDocument document = WordDocument.Create();
        document.Theme.MinorFont = "Thin Face";
        document.AddList(WordListStyle.Numbered).AddItem("A");
        document.AddList(WordListStyle.Bulleted).AddItem("A");
        WordPartXml.EditNumbering(document, numbering => {
            foreach (W.Level level in numbering.Descendants<W.Level>()) {
                if (level.NumberingFormat?.Val?.Value == W.NumberFormatValues.Bullet) level.LevelText = new W.LevelText { Val = "\u2022" };
                level.NumberingSymbolRunProperties = new W.NumberingSymbolRunProperties(
                    "<w:rPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:rFonts " + fonts + "/><w:sz w:val=\"40\"/></w:rPr>");
            }
        });
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Wide Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, 'A', '1', '.', 0x2022)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Thin Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, 'A', '1', '.', 0x2022)));
        using PdfPigDocument pdf = Export(document, options);
        Assert.Equal(number, pdf.GetPage(1).Letters.First(letter => letter.Value == "1").Width, 1);
        Assert.Equal(bullet, pdf.GetPage(1).Letters.First(letter => letter.Value == "\u2022").Width, 1);
    }

    // Numbers in circles go up to 20; Word writes larger ones without a circle.
    [Fact]
    public void ListLabelsUseNumbersInCircles() {
        using WordDocument document = WordDocument.Create();
        WordList list = document.AddList(WordListStyle.Numbered);
        for (int item = 1; item <= 21; item++) list.AddItem("Item " + item);
        WordPartXml.EditNumbering(document, numbering => {
            foreach (W.Level level in numbering.Descendants<W.Level>()) {
                level.NumberingFormat = new W.NumberingFormat { Val = W.NumberFormatValues.DecimalEnclosedCircle };
                level.LevelText = new W.LevelText { Val = "%" + (level.LevelIndex! + 1) };
                level.NumberingSymbolRunProperties = new W.NumberingSymbolRunProperties(new W.RunFonts { Ascii = "Circle Face", HighAnsi = "Circle Face", EastAsia = "Circle Face" });
            }
        });
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Circle Face",
            ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, blankSpace: true, ' ', '1', '2', 0x2460, 0x2473)));
        using PdfPigDocument pdf = Export(document, options);
        var labels = pdf.GetPage(1).GetWords().Select(word => word.Text).Where(text => text != "Item").ToList();
        Assert.Equal("\u2460", labels[0]);
        Assert.Equal("\u2473 20 21 21", string.Join(" ", labels.Skip(labels.Count - 4)));
    }

    // A bookmark behind a run of small capitals that goes on over two pages is on the second one, in the body and in a cell, with and without tracked changes shown.
    [Theory]
    [InlineData(false, WordPdfMarkupView.AllMarkup)]
    [InlineData(false, WordPdfMarkupView.Final)]
    [InlineData(true, WordPdfMarkupView.AllMarkup)]
    [InlineData(true, WordPdfMarkupView.Final)]
    public void SaveAsPdf_BookmarkBehindTheLastWordCountsForThePageOfThatWord(bool cell, WordPdfMarkupView markup) {
        string text = "<w:p><w:pPr><w:widowControl w:val=\"0\"/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"800\" w:lineRule=\"exact\"/><w:ind w:right=\"" + Twips(cell ? 320D : 440D) +
            "\"/></w:pPr><w:r><w:rPr><w:smallCaps/></w:rPr><w:t>Alpha Worda Wordb Wordc</w:t></w:r><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:bookmarkEnd w:id=\"1\"/></w:p>";
        using WordDocument document = Load("<w:p>" + FieldRuns("PAGEREF target", "9") + "</w:p>" + Exact("TOP", 680D) + (cell ? Table(400D, Row(Cell(400D, text))) : text));
        using PdfPigDocument pdf = Export(document, markup: markup);
        Assert.Contains("LPHA", pdf.GetPage(1).Text);
        Assert.Contains("ORDC", pdf.GetPage(2).Text);
        Assert.Equal("2", pdf.GetPage(1).GetWords().First().Text);
    }
}
