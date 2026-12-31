using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // The note's only line is 750 points tall and the page holds 698. Word starts a new page for its reference, goes on
    // with the text there and gives the note the page after it, which used to stop the conversion.
    [Theory]
    [InlineData("<w:spacing w:line=\"15000\" w:lineRule=\"exact\"/>", "TALL")]
    [InlineData("<w:keepLines/>", "LONG")]
    public void SaveAsPdf_FootnoteTallerThanAPageGoesOnThePageAfterItsReference(string properties, string name) {
        string text = name == "TALL" ? name : name + string.Concat(Enumerable.Repeat(" words", 900));
        string Line(string word, string more = "") => $"<w:p><w:r><w:t>{word}</w:t></w:r>{more}</w:p>";
        using PdfPigDocument pdf = RenderTextFlow(Line("BEFORE") + Line("REFERENCE", "<w:r><w:footnoteReference w:id=\"1\"/></w:r>") + Line("AFTER"),
            string.Format(TextFlowDefaults, string.Empty),
            footnotes: $"<w:footnote w:id=\"1\"><w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p></w:footnote>");

        int Page(string word) => Assert.Single(pdf.GetPages(), page => page.GetWords().Any(item => item.Text.StartsWith(word, StringComparison.Ordinal))).Number;
        Assert.Equal(new[] { 1, 2, 2, 3 }, new[] { Page("BEFORE"), Page("REFERENCE"), Page("AFTER"), Page(name) });
    }

    // A note that begins with a table stays below its reference when the table fits there whole.
    [Fact]
    public void SaveAsPdf_FootnoteThatBeginsWithANestedTableStaysWithItsReference() {
        string Line(string word, string more = "") => $"<w:p><w:r><w:t>{word}</w:t></w:r>{more}</w:p>";
        string Table(string content) => "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
            $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc></w:tr></w:tbl>";
        using PdfPigDocument pdf = RenderTextFlow(Line("REFERENCE", "<w:r><w:footnoteReference w:id=\"1\"/></w:r>") + Line("AFTER"),
            string.Format(TextFlowDefaults, string.Empty),
            footnotes: $"<w:footnote w:id=\"1\">{Table(Line("OUTER") + Table(Line("INNER")) + "<w:p/>")}{Line("END")}</w:footnote>");

        Assert.Equal(new[] { "REFERENCE", "AFTER", "OUTER", "INNER", "END" },
            Assert.Single(pdf.GetPages()).GetWords().Where(word => word.Text.Length > 1 && char.IsLetter(word.Text[1]))
                .OrderByDescending(word => word.BoundingBox.Bottom).Select(word => word.Text.TrimEnd('1')));
    }

    // Fifty rows of 13.8 points do not leave the body a line inside its margins. Up to Word 2010 a header or footer shows
    // only the rows that fit in half of the page. Word 2013 shows those that fit in 40% of it, and gives each page one line of
    // the body where the whole header or footer leaves it.
    [Theory]
    [InlineData(14, false, 28, 1)]
    [InlineData(14, true, 28, 1)]
    [InlineData(15, false, 22, 3)]
    [InlineData(15, true, 22, 3)]
    public void SaveAsPdf_HeaderOrFooterTableTooTallForItsPageLeavesRoomForTheBody(int mode, bool footer, int rows, int pages) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.CompatibilitySettings.CompatibilityMode = (WordCompatibilityMode)mode;
        WordPageSetup setup = document.Sections[0].PageSetup;
        setup.Size.PaperSize = WordPaperSize.Letter;
        setup.Margins.Top = setup.Margins.Bottom = OfficeLength.Points(72D);
        setup.Margins.HeaderDistance = setup.Margins.FooterDistance = OfficeLength.Points(36D);
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordTable table = story.AddTable(50, 1, WordTableStyle.TableNormal);
        for (int row = 0; row < 50; row++) table.Rows[row].Cells[0].Paragraphs[0].Text = "ROW" + row;
        // What is set for one row must not reach a table that lost that row.
        table.Rows[49].MinimumHeight = OfficeLength.Points(5D);
        story.AddParagraph();
        for (int line = 0; line < 3; line++) document.AddParagraph("BODY" + line);

        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(pages, pdf.NumberOfPages);
        foreach (var page in pdf.GetPages()) {
            var words = page.GetWords().ToList();
            Assert.Equal(Enumerable.Range(0, rows).Select(row => "ROW" + row), words.Where(word => word.Text.StartsWith("ROW", StringComparison.Ordinal))
                .OrderByDescending(word => word.BoundingBox.Bottom).Select(word => word.Text));
            double body = words.Where(word => word.Text.StartsWith("BODY", StringComparison.Ordinal)).Max(word => word.BoundingBox.Bottom);
            // The first line of the body follows the header, and starts at the top margin above a footer.
            double expected = footer ? 72D + 13.8D : 36D + (mode == 14 ? rows : 51) * 13.8D + 13.8D;
            Assert.InRange(page.Height - body, expected - 4D, expected);
        }
    }

    // The page holds a note and has room for one more line, but not for that line's note. Up to Word 2010 the line stays,
    // ends the page and its note opens the next one, unless the paragraph can break before it. Word 2013 always moves the
    // line along with its note. The space below the paragraph does not have to fit when the note leaves. Both notes of a line
    // leave together, although the first one has room without that space.
    [Theory]
    [InlineData(14, false, 1)]
    [InlineData(14, false, 1, 240)]
    [InlineData(14, true, 2)]
    [InlineData(15, false, 2)]
    [InlineData(14, false, 1, 400, 160)]
    public void SaveAsPdf_LineWhoseNoteHasNoRoomEndsThePageInOlderLayouts(int mode, bool insideParagraph, int expected, int spaceAfter = 0, int twoNotes = 0) {
        string opening = insideParagraph ? string.Concat(Enumerable.Repeat("OPENING</w:t><w:br/><w:t>", 5)) : string.Empty;
        string rest = insideParagraph ? "<w:r><w:br/><w:t>REST</w:t><w:br/><w:t>REST</w:t></w:r>" : string.Empty;
        string Line(string word, int height, string more = "", int after = 0) =>
            $"<w:p><w:pPr><w:spacing w:after=\"{after}\" w:line=\"{height}\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>{word}</w:t></w:r>{more}</w:p>";
        string Reference(int id) => $"<w:r><w:footnoteReference w:id=\"{id}\"/></w:r>";
        using PdfPigDocument pdf = RenderTextFlow(Line("START", 400, Reference(1)) + string.Concat(Enumerable.Repeat(Line("FILL", 400), insideParagraph ? 29 : twoNotes > 0 ? 31 : 32)) +
            (twoNotes > 0 ? Line("ROOM", twoNotes) : string.Empty) +
            Line(opening + "NOTED", 240, Reference(2) + (twoNotes > 0 ? Reference(3) : string.Empty) + rest, spaceAfter) + Line("AFTER", 20), string.Format(TextFlowDefaults, string.Empty), compatibilityMode: mode,
            footnotes: string.Concat(Enumerable.Range(1, twoNotes > 0 ? 3 : 2).Select(id => $"<w:footnote w:id=\"{id}\"><w:p><w:r><w:t>NOTE{id}</w:t></w:r></w:p></w:footnote>")));

        int Page(string word) => Assert.Single(pdf.GetPages(), page => page.GetWords().Any(item => item.Text.StartsWith(word, StringComparison.Ordinal))).Number;
        Assert.Equal(new[] { 1, expected, 2, 2 }, new[] { Page("NOTE1"), Page("NOTED"), Page("AFTER"), Page("NOTE2") });
        if (twoNotes > 0) Assert.Equal(2, Page("NOTE3"));
    }

    // The note of the first line does not fit on any page and waits for the next one. The note of the line after it comes later,
    // and in the current layout that line itself stays where it is.
    [Theory]
    [InlineData(14, 3)]
    [InlineData(15, 1)]
    public void SaveAsPdf_NoteAfterOneThatWaitsForTheNextPageKeepsItsPlaceInTheOrder(int mode, int page) {
        string Line(string word, int id) => $"<w:p><w:r><w:t>{word}</w:t></w:r><w:r><w:footnoteReference w:id=\"{id}\"/></w:r></w:p>";
        string Note(int id, string word, string properties) => $"<w:footnote w:id=\"{id}\"><w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{word}</w:t></w:r></w:p></w:footnote>";
        using PdfPigDocument pdf = RenderTextFlow(Line("FIRST", 1) + Line("SECOND", 2), string.Format(TextFlowDefaults, string.Empty), compatibilityMode: mode,
            footnotes: Note(1, "TALL", "<w:spacing w:line=\"15000\" w:lineRule=\"exact\"/>") + Note(2, "SHORT", ""));

        Assert.Equal(new[] { "TALL", "SHORT" }, pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text).Where(text => text is "TALL" or "SHORT"));
        Assert.Contains(pdf.GetPage(page).GetWords(), word => word.Text.StartsWith("SECOND", StringComparison.Ordinal));
    }

    // The mark after the last page break of the document stays on the page of the break, so no empty page follows. A second
    // break, a space or another paragraph takes the next page.
    [Theory]
    [InlineData("<w:p><w:r><w:t>TEXT</w:t></w:r><w:r><w:br w:type=\"page\"/></w:r></w:p>", 1)]
    [InlineData("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>", 1)]
    [InlineData("<w:p><w:r><w:br w:type=\"page\"/></w:r><w:r><w:br w:type=\"page\"/></w:r></w:p>", 2)]
    [InlineData("<w:p><w:r><w:br w:type=\"page\"/></w:r><w:r><w:t xml:space=\"preserve\"> </w:t></w:r></w:p>", 2)]
    [InlineData("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p><w:p/>", 2)]
    public void SaveAsPdf_PageBreakThatEndsTheDocumentAddsNoEmptyPage(string content, int pages) {
        foreach (WordCompatibilityMode mode in new[] { WordCompatibilityMode.Word2010, WordCompatibilityMode.Word2013 }) {
            using WordDocument document = LoadReviewMarkupDocument("<w:p><w:r><w:t>FIRST</w:t></w:r></w:p>" + content);
            document.CompatibilitySettings.CompatibilityMode = mode;
            using PdfPigDocument pdf = OpenJoinedParagraphPdf(document);
            Assert.Equal(pages, pdf.NumberOfPages);
        }
    }

    // A paragraph that only ends its section takes no room after text. After a table Word 2013 gives it its line and spacing.
    [Theory]
    [InlineData(14, 0D)]
    [InlineData(15, 40D)]
    public void SaveAsPdf_SectionMarkAfterATableTakesItsLineSinceWord2013(int mode, double room) {
        const string margins = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        double Next(string mark) {
            using WordDocument document = LoadReviewMarkupDocument(
                "<w:tbl><w:tblPr><w:tblW w:w=\"3000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>" +
                "<w:p><w:r><w:t>CELL</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" + mark + "<w:p><w:r><w:t>NEXT</w:t></w:r></w:p>",
                sectionXml: "<w:type w:val=\"continuous\"/>" + margins);
            document.CompatibilitySettings.CompatibilityMode = (WordCompatibilityMode)mode;
            using PdfPigDocument pdf = OpenJoinedParagraphPdf(document);
            return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "NEXT").Letters[0].StartBaseLine.Y;
        }
        Assert.Equal(room, Next(string.Empty) - Next("<w:p><w:pPr><w:spacing w:before=\"200\" w:after=\"0\" w:line=\"600\" w:lineRule=\"exact\"/><w:sectPr>" + margins + "</w:sectPr></w:pPr></w:p>"), 0.1D);
    }

    // The paragraph that ends the first section follows a page break. The next section is continuous but on other paper, so it
    // starts a page anyway. An empty mark then needs no page of its own; one with text does. When the export sets one paper
    // for both sections, the page break is the only thing that starts the page.
    [Theory]
    [InlineData("", 2)]
    [InlineData("<w:r><w:t>MARK</w:t></w:r>", 3)]
    [InlineData("", 2, true)]
    public void SaveAsPdf_EmptySectionMarkAfterAPageBreakLeavesNoBlankPageBeforeOtherPaper(string content, int pages, bool onePaper = false) {
        const string margins = "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t>FIRST</w:t></w:r><w:r><w:br w:type=\"page\"/></w:r></w:p>" +
            "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + margins + "</w:sectPr></w:pPr>" + content + "</w:p><w:p><w:r><w:t>LAST</w:t></w:r></w:p>",
            sectionXml: "<w:type w:val=\"continuous\"/><w:pgSz w:w=\"15840\" w:h=\"12240\" w:orient=\"landscape\"/>" + margins);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = onePaper ? OfficePageSizes.Letter : null
        }).ToBytes());

        Assert.Equal(pages, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(pages).GetWords(), word => word.Text == "LAST");
    }

    // With the option that keeps the tab after a number off the text indent, custom stops come first. Without one, the
    // nearer of the text indent and the next default stop counts, here 90 and 72 points into the text area for a number at 54.
    [Theory]
    [InlineData(14, 1800, 72D)]
    [InlineData(15, 1800, 90D)]
    [InlineData(14, 1400, 70D)]
    public void SaveAsPdf_NumberTabOffTheIndentTakesTheNearerDefaultStop(int mode, int indent, double text) {
        using PdfPigDocument pdf = RenderTextFlow("<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>TEXT</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty), $"<w:pPr><w:ind w:left=\"{indent}\" w:hanging=\"{indent - 1080}\"/></w:pPr>",
            compatibilityMode: mode, compatibility: "<w:doNotUseIndentAsNumberingTabStop/>");
        Assert.Equal(72D + text, TextFlowWord(pdf, "TEXT").X, 1);
    }

    // The list level underlines its number, not the gap after it, and leaves out an underline or strike of the paragraph's own text.
    [Theory]
    [InlineData("<w:rPr><w:u w:val=\"single\"/></w:rPr>", "", 90D)]
    [InlineData("", "<w:rPr><w:u w:val=\"single\"/></w:rPr>", 108D)]
    [InlineData("<w:rPr><w:strike w:val=\"0\"/></w:rPr>", "<w:rPr><w:strike/></w:rPr>", 108D)]
    public void SaveAsPdf_ListLevelDecidesTheLinesOnItsNumber(string level, string run, double left) {
        using PdfPigDocument pdf = RenderTextFlow($"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>{run}</w:pPr><w:r>{run}<w:t>TEXT</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty), "<w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>" + level);

        UglyToad.PdfPig.Core.PdfRectangle rule = Assert.Single(pdf.GetPage(1).Paths).GetBoundingRectangle()!.Value;
        Assert.Equal(left, rule.Left, 1);
        Assert.InRange(rule.Width, 5D, left == 90D ? 10D : 40D);
    }

    // A document that updates its styles on opening and names no template shows Word's own Normal style, 12 point text
    // with 8 points after it, whatever the document stores. Another style keeps its own look, also as the default one.
    [Theory]
    [InlineData("<w:linkStyles/>", "Normal", 12D, 24D)]
    [InlineData("<w:linkStyles/>", "normal", 12D, 24D)]
    [InlineData("<w:linkStyles/>", "Letter Text", 10D, 11.5D)]
    [InlineData(null, "Normal", 10D, 11.5D)]
    public void SaveAsPdf_AutomaticallyUpdatedNormalStyleComesFromWordsTemplate(string? settings, string defaultStyle, double size, double advance) {
        using PdfPigDocument pdf = RenderTextFlow("<w:p><w:r><w:t>FIRST</w:t></w:r></w:p><w:p><w:r><w:t>SECOND</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Default\"><w:name w:val=\"" + defaultStyle + "\"/></w:style>", settings: settings);

        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Equal(size, letter.PointSize, 1));
        Assert.InRange(TextFlowWord(pdf, "FIRST").Y - TextFlowWord(pdf, "SECOND").Y, advance - 1D, advance + 2D);
    }
}
