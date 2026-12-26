using System.IO.Compression;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Which lines have a change bar, how far the bars reach and where they stand, as in Word's own PDF export.
public partial class Word {
    private const string BarLineSpacing = "<w:spacing w:before=\"120\" w:after=\"200\" w:line=\"240\" w:lineRule=\"auto\"/>";

    private static List<PdfRectangle> ChangeBars(UglyToad.PdfPig.Content.Page page) =>
        page.Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle())
            .Where(box => box is { Width: < 1.5D, Height: > 5D }).Select(box => box!.Value).OrderByDescending(box => box.Top).ToList();

    [Fact]
    public void SaveAsPdf_ChangeBarCoversItsLinesAndTheirParagraphSpacing() {
        string Line(string text, bool inserted) => "<w:p><w:pPr>" + BarLineSpacing + "</w:pPr>" +
            (inserted ? "<w:ins w:id=\"5\" " + ReviewMarkupRevision + "><w:r><w:t>" + text + "</w:t></w:r></w:ins>" : "<w:r><w:t>" + text + "</w:t></w:r>") + "</w:p>";
        using WordDocument document = LoadReviewMarkupDocument(Line("First", false) + Line("Second", true) + Line("Third", false),
            sectionXml: "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"2880\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>");
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        Assert.Equal(BalloonBaseline(pdf, "Second") - BalloonBaseline(pdf, "Third"), bar.Height, 0.05D);
        // The spacing after the line is the last part of it.
        Assert.InRange(BalloonBaseline(pdf, "Second") - bar.Bottom, 11D, 15D);
        // Half an inch from the text at most.
        Assert.Equal(108D, bar.Left, 0.05D);
    }

    [Theory]
    [InlineData("paragraph", "One")]
    [InlineData("mark", "Three")]
    [InlineData("run", "Two")]
    [InlineData("spaces", "Three")]
    [InlineData("row", "One Two Three")]
    [InlineData("cell", "One Two Three")]
    public void SaveAsPdf_ChangeBarStandsBesideTheLinesThatChanged(string scenario, string changed) {
        const string breakLine = "<w:r><w:br/></w:r>";
        string properties = scenario switch {
            "paragraph" => "<w:pPr><w:jc w:val=\"left\"/><w:pPrChange w:id=\"5\" " + ReviewMarkupRevision + "><w:pPr/></w:pPrChange></w:pPr>",
            "mark" => "<w:pPr><w:rPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr>",
            _ => string.Empty
        };
        string body = BalloonParagraph(properties, BalloonRun("One"), breakLine,
            BalloonRun("Two", scenario == "run" ? "<w:b/><w:rPrChange w:id=\"5\" " + ReviewMarkupRevision + "><w:rPr/></w:rPrChange>" : ""), breakLine, BalloonRun("Three"),
            scenario == "spaces" ? "<w:ins w:id=\"5\" " + ReviewMarkupRevision + ">" + BalloonRun("  ") + "</w:ins>" : "");
        if (scenario == "row")
            body = "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:trPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + "/></w:trPr><w:tc>" + body + "</w:tc></w:tr></w:tbl>" + BalloonParagraph();
        // A row and a cell in content controls belong to the table like any other.
        if (scenario == "cell")
            body = "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:sdt><w:sdtContent><w:tr><w:sdt><w:sdtContent><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/><w:tcPrChange w:id=\"5\" " + ReviewMarkupRevision +
                "><w:tcPr/></w:tcPrChange></w:tcPr>" + body + "</w:tc></w:sdtContent></w:sdt></w:tr></w:sdtContent></w:sdt></w:tbl>" + BalloonParagraph();
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        Assert.Equal(changed.Split(' '), new[] { "One", "Two", "Three" }.Where(word => BalloonBaseline(pdf, word) is var y && y > bar.Bottom && y < bar.Top));
    }

    // A word without spaces wraps over a narrow column and goes on in a wider one. Changed paragraph formatting marks its first line, a changed mark its last one.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_ChangeBarOfALongWordStandsBesideItsFirstOrLastLine(bool formatting) {
        string properties = formatting ? "" : "<w:rPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + "/></w:rPr>";
        string body = NarrowThenWideColumn("<w:r><w:rPr><w:lang w:val=\"en-US\"/></w:rPr><w:t>" + new string('w', 55) + "</w:t></w:r>", 2600, properties);
        if (formatting) body = body.Replace("</w:sectPr></w:pPr>", "</w:sectPr><w:pPrChange w:id=\"5\" " + ReviewMarkupRevision + "><w:pPr/></w:pPrChange></w:pPr>");
        using PdfPigDocument pdf = RenderTextFlow(body, MonospacedDefaults, settings: "<w:autoHyphenation/>", markup: WordPdfMarkupView.Inline);

        List<UglyToad.PdfPig.Content.Letter> letters = pdf.GetPage(1).Letters.Where(letter => letter.Value == "w").ToList();
        Assert.Equal(55, letters.Count);
        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        double first = letters.Max(letter => letter.StartBaseLine.Y), last = letters.Where(letter => letter.StartBaseLine.X > 150D).Min(letter => letter.StartBaseLine.Y);
        Assert.InRange(formatting ? first : last, bar.Bottom, bar.Top);
        Assert.InRange(bar.Height, 5D, 15D);
    }

    // A line break at the end leaves an empty last line, where the paragraph mark stands.
    [Theory]
    [InlineData("paragraph", "", "One")]
    [InlineData("mark", "", "Mark")]
    [InlineData("mark", " ", "Mark")]
    [InlineData("both", "", "One Mark")]
    public void SaveAsPdf_ChangeBarsOfAParagraphThatEndsWithALineBreak(string scenario, string behind, string changed) {
        const string breakLine = "<w:r><w:br/></w:r>";
        string properties = "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/><w:jc w:val=\"center\"/><w:rPr>" + (scenario == "paragraph" ? "" : "<w:ins w:id=\"5\" " + ReviewMarkupRevision + "/>") + "</w:rPr>" +
            (scenario == "mark" ? "" : "<w:pPrChange w:id=\"6\" " + ReviewMarkupRevision + "><w:pPr/></w:pPrChange>") + "</w:pPr>";
        using WordDocument document = LoadReviewMarkupDocument(BalloonParagraph(properties, BalloonRun("One"), breakLine, BalloonRun("Two"), breakLine,
            behind.Length == 0 ? "" : BalloonRun(behind)) + BalloonParagraph(BalloonRun("Next")));
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        double one = BalloonBaseline(pdf, "One"), two = BalloonBaseline(pdf, "Two");
        var lines = new Dictionary<string, double> { ["One"] = one, ["Two"] = two, ["Mark"] = two - (one - two), ["Next"] = BalloonBaseline(pdf, "Next") };
        List<PdfRectangle> bars = ChangeBars(pdf.GetPage(1));
        Assert.Equal(changed.Split(' '), lines.Where(line => bars.Any(bar => line.Value > bar.Bottom && line.Value < bar.Top)).Select(line => line.Key));
    }

    // A changed space (+) or changed hidden text (h) at the end of a line marks that line, and not the one behind the line break (/).
    [Theory]
    [InlineData("a+/", false, "0")]
    [InlineData("a/+", false, "1")]
    [InlineData("a+/", true, "0 1")]
    [InlineData("a+/a", false, "0")]
    [InlineData("a/+/", false, "1")]
    [InlineData("ah/a", false, "0")]
    public void SaveAsPdf_ChangeBarOfASpaceStandsBesideItsOwnLine(string content, bool mark, string changed) {
        const string inserted = "<w:ins w:id=\"5\" " + ReviewMarkupRevision;
        string spacing = "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/><w:rPr>" + (mark ? inserted + "/>" : "") + "</w:rPr></w:pPr>";
        string runs = string.Concat(content.Select(part => part switch {
            '+' => inserted + ">" + BalloonRun(" ") + "</w:ins>",
            'h' => inserted + ">" + BalloonRun("Hidden", "<w:vanish/>") + "</w:ins>",
            '/' => "<w:r><w:br/></w:r>",
            _ => BalloonRun("Text")
        }));
        using WordDocument document = LoadReviewMarkupDocument(BalloonParagraph(spacing.Replace(inserted + "/>", ""), BalloonRun("Before")) +
            BalloonParagraph(spacing, runs) + BalloonParagraph(BalloonRun("Next")));
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        double before = BalloonBaseline(pdf, "Before");
        int lines = content.Count(part => part == '/') + 1;
        double pitch = (before - BalloonBaseline(pdf, "Next")) / (lines + 1);
        List<PdfRectangle> bars = ChangeBars(pdf.GetPage(1));
        Assert.Equal(changed, string.Join(" ", Enumerable.Range(0, lines).Where(line => before - pitch * (line + 1) is var y && bars.Any(bar => y > bar.Bottom && y < bar.Top))));
    }

    // One bar covers changed lines less than a tenth of an inch apart, whether their text or their rows were inserted.
    [Theory]
    [InlineData(true, 70, 1)]
    [InlineData(false, 70, 1)]
    [InlineData(true, 80, 2)]
    [InlineData(false, 80, 2)]
    public void SaveAsPdf_ChangeBarsJoinOverSmallGapsBetweenTableRows(bool rowsInserted, int margin, int bars) {
        string inserted = "<w:ins w:id=\"5\" " + ReviewMarkupRevision;
        string Row(string text) => "<w:tr><w:trPr>" + (rowsInserted ? inserted + "/>" : "") + "</w:trPr><w:tc><w:tcPr><w:tcMar><w:top w:w=\"" + margin + "\" w:type=\"dxa\"/><w:bottom w:w=\"" + margin + "\" w:type=\"dxa\"/></w:tcMar></w:tcPr>" +
            BalloonParagraph(rowsInserted ? BalloonRun(text) : inserted + ">" + BalloonRun(text) + "</w:ins>") + "</w:tc></w:tr>";
        using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" + Row("One") + Row("Two") + "</w:tbl>" + BalloonParagraph());
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        Assert.Equal(bars, ChangeBars(pdf.GetPage(1)).Count);
    }

    // The tenth of an inch is measured on the paper, where a page beside the markup pane is smaller.
    [Fact]
    public void SaveAsPdf_ChangeBarsJoinOverALargerGapBesideTheMarkupPane() {
        string Row(string text) => "<w:tr><w:tc><w:tcPr><w:tcMar><w:top w:w=\"80\" w:type=\"dxa\"/><w:bottom w:w=\"80\" w:type=\"dxa\"/></w:tcMar></w:tcPr>" +
            BalloonParagraph("<w:ins w:id=\"5\" " + ReviewMarkupRevision + ">" + BalloonRun(text) + "</w:ins>") + "</w:tc></w:tr>";
        using PdfPigDocument pdf = RenderBalloons("<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" + Row("One") + Row("Two") + "</w:tbl>" +
            BalloonParagraph(CommentStart, BalloonRun("Reviewed"), CommentEnd, CommentMark), BalloonComment(1, "Check"));

        Assert.Single(ChangeBars(pdf.GetPage(1)));
    }

    // The spacing of a changed paragraph belongs to its first and last line, and a border doesn't change that.
    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void SaveAsPdf_ChangeBarOfABorderedParagraphCoversItsSpacing(bool top, bool bottom) {
        PdfRectangle Bar(string borders) {
            using WordDocument document = LoadReviewMarkupDocument(BalloonParagraph(BalloonRun("Before")) + BalloonParagraph(
                "<w:pPr>" + borders + "<w:spacing w:before=\"200\" w:after=\"300\"/></w:pPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + ">" + BalloonRun("Changed") + "</w:ins>") + BalloonParagraph(BalloonRun("After")));
            using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
            return Assert.Single(ChangeBars(pdf.GetPage(1)));
        }
        const string line = " w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"auto\"/>";

        // Each border adds its space of 4 points and its width of 1 point.
        Assert.Equal(Bar("").Height + (top ? 5D : 0D) + (bottom ? 5D : 0D),
            Bar("<w:pBdr>" + (top ? "<w:top" + line : "") + (bottom ? "<w:bottom" + line : "") + "</w:pBdr>").Height, 0.1D);
    }

    // The spacing before a paragraph is part of its first line, also where that line is empty or the first of the document.
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_ChangeBarCoversTheSpacingBeforeAnEmptyOrFirstParagraph(bool first, bool text) {
        PdfRectangle Bar(int before) {
            string changed = "<w:p><w:pPr><w:spacing w:before=\"" + before + "\" w:after=\"0\"/><w:rPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr>" + (text ? BalloonRun("Changed") : "") + "</w:p>";
            using WordDocument document = LoadReviewMarkupDocument((first ? "" : BalloonParagraph("<w:pPr><w:spacing w:after=\"0\"/></w:pPr>", BalloonRun("Before"))) + changed + BalloonParagraph(BalloonRun("After")));
            using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
            return Assert.Single(ChangeBars(pdf.GetPage(1)));
        }
        PdfRectangle plain = Bar(0), spaced = Bar(300);

        Assert.Equal(plain.Top, spaced.Top, 0.05D);
        Assert.Equal(plain.Height + 15D, spaced.Height, 0.05D);
    }

    // Word marks a whole table when the formatting of the table, its columns or any of its rows or cells changed.
    [Theory]
    [InlineData("table")]
    [InlineData("grid")]
    [InlineData("exceptions")]
    [InlineData("row")]
    [InlineData("cell")]
    [InlineData("none")]
    [InlineData("table", true)]
    public void SaveAsPdf_ChangeBarStandsBesideEveryLineOfATableWithChangedFormatting(string scenario, bool inControl = false) {
        string Change(string part, string properties) => scenario == part ? "<w:" + properties + "Change w:id=\"5\" " + ReviewMarkupRevision + "><w:" + properties + "/></w:" + properties + "Change>" : "";
        string Row(string text, bool changed) => "<w:tr><w:tblPrEx>" + (changed ? Change("exceptions", "tblPrEx") : "") + "</w:tblPrEx><w:trPr>" + (changed ? Change("row", "trPr") : "") + "</w:trPr><w:tc><w:tcPr>" +
            (changed ? Change("cell", "tcPr") : "") + "</w:tcPr>" + (inControl ? "<w:sdt><w:sdtContent>" : "") + BalloonParagraph(BalloonRun(text)) + BalloonParagraph(BalloonRun(text + "Next")) + (inControl ? "</w:sdtContent></w:sdt>" : "") + "</w:tc></w:tr>";
        string grid = scenario == "grid" ? "<w:tblGridChange w:id=\"5\"><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid></w:tblGridChange>" : "";
        using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblPr>" + Change("table", "tblPr") + "</w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/>" + grid + "</w:tblGrid>" +
            Row("One", false) + Row("Two", true) + "</w:tbl>" + BalloonParagraph(BalloonRun("After")));
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        List<PdfRectangle> bars = ChangeBars(pdf.GetPage(1));
        string[] lines = { "One", "OneNext", "Two", "TwoNext", "After" };
        Assert.Equal(scenario == "none" ? Array.Empty<string>() : lines.Take(4), lines.Where(line => BalloonBaseline(pdf, line) is var y && bars.Any(bar => y > bar.Bottom && y < bar.Top)));
    }

    [Fact]
    public void SaveAsPdf_ChangeBarReachesBelowChangedLinesThatStandSideBySide() {
        PdfRectangle Bar(bool both) {
            string Cell(string text, bool changed) => "<w:tc>" + BalloonParagraph(changed ? "<w:ins w:id=\"5\" " + ReviewMarkupRevision + ">" + BalloonRun(text) + "</w:ins>" : BalloonRun(text)) + "</w:tc>";
            using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>" + Cell("One", true) + Cell("Two", both) + "</w:tr></w:tbl>" + BalloonParagraph());
            using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
            return Assert.Single(ChangeBars(pdf.GetPage(1)));
        }
        PdfRectangle alone = Bar(false), beside = Bar(true);

        Assert.Equal(alone.Top, beside.Top, 0.05D);
        Assert.Equal(alone.Bottom - 7.2D, beside.Bottom, 0.05D);
    }

    // The end of a cell can't be inserted without the cell, so only the empty line above it is a change.
    [Fact]
    public void SaveAsPdf_ChangeBarStandsBesideAnInsertedEmptyLineOfACellButNotItsEnd() {
        const string mark = "<w:pPr><w:rPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr>";
        using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>" + BalloonParagraph(BalloonRun("One")) + "<w:p>" + mark + "</w:p>" +
            "<w:p>" + mark + BalloonRun("Three") + "</w:p></w:tc></w:tr></w:tbl>" + BalloonParagraph());
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        Assert.True(bar.Top < BalloonBaseline(pdf, "One") && bar.Bottom > BalloonBaseline(pdf, "Three"));
    }

    // Paragraphs in custom XML belong to the cell like any other, so only the last of them ends it.
    [Theory]
    [InlineData("{0}<w:customXml w:element=\"part\">{1}</w:customXml>", true)]
    [InlineData("{1}<w:customXml w:element=\"part\">{0}</w:customXml>", false)]
    public void SaveAsPdf_ChangeBarOfAParagraphMarkBesideCustomXml(string cell, bool marked) {
        string inserted = "<w:p><w:pPr><w:rPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr><w:r><w:t>Inserted</w:t></w:r></w:p>";
        using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>" +
            string.Format(cell, inserted, BalloonParagraph("", BalloonRun("Plain"))) + "</w:tc></w:tr></w:tbl>" + BalloonParagraph());
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        Assert.Equal(marked ? 1 : 0, ChangeBars(pdf.GetPage(1)).Count);
    }

    [Fact]
    public void SaveAsPdf_TrackedEmptyParagraphKeepsItsPlaceBesideATable() {
        PdfPigDocument Render(bool tracked) {
            string empty = "<w:p><w:pPr><w:rPr>" + (tracked ? "<w:del w:id=\"5\" " + ReviewMarkupRevision + "/>" : "") + "</w:rPr></w:pPr></w:p>";
            using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblPr><w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpX=\"0\" w:tblpY=\"1\"/><w:tblW w:w=\"8600\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
                "<w:tblGrid><w:gridCol w:w=\"8600\"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val=\"3000\"/></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl>" + empty + BalloonParagraph(BalloonRun("Next")));
            return OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        }
        using PdfPigDocument plain = Render(false);
        using PdfPigDocument tracked = Render(true);

        double baseline = BalloonBaseline(plain, "Next");
        Assert.Equal(baseline, BalloonBaseline(tracked, "Next"), 0.01D);
        Assert.InRange(Assert.Single(ChangeBars(tracked.GetPage(1))).Bottom, baseline + 5D, baseline + 30D);
    }

    // The line spacing below an empty line can run past the end of the page, which moves neither the line nor its bar.
    [Fact]
    public void SaveAsPdf_ChangeBarOfAnEmptyLineAtThePageEndStartsAtTheTopOfTheLine() {
        string body = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"12600\" w:lineRule=\"exact\"/></w:pPr>" + BalloonRun("Filler") + "</w:p>" +
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"480\" w:lineRule=\"auto\"/><w:rPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr></w:p>" + BalloonParagraph(BalloonRun("Next"));
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        // The first paragraph takes 630 of the 648 points between the margins.
        Assert.Equal(792D - 72D - 630D, Assert.Single(ChangeBars(pdf.GetPage(1))).Top, 0.05D);
    }

    [Fact]
    public void SaveAsPdf_ChangeBarStandsBesideAnEquationOfATableWithChangedFormatting() {
        static string Table(string change) => "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/>" + change + "</w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:p>" +
            "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>a=b</m:t></m:r></m:oMath></m:oMathPara></w:p></w:tc></w:tr></w:tbl><w:p/>";
        int Bars(string change) {
            using WordDocument document = LoadReviewMarkupDocument(Table(change));
            using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
            return ChangeBars(pdf.GetPage(1)).Count();
        }
        Assert.Equal(0, Bars(string.Empty));
        Assert.Equal(1, Bars("<w:tblPrChange w:id=\"5\" " + ReviewMarkupRevision + "><w:tblPr/></w:tblPrChange>"));
    }

    [Fact]
    public void SaveAsPdf_TrackedEmptyParagraphOfATextBoxHasAChangeBar() {
        const string empty = "<w:p><w:pPr><w:rPr><w:ins w:id=\"5\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr></w:p>";
        string box = "<w:r><w:drawing><wp:anchor xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
            "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp:posOffset>2540000</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>2540000</wp:posOffset></wp:positionV>" +
            "<wp:extent cx=\"2540000\" cy=\"1270000\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"Box\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
            "<wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"2540000\" cy=\"1270000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>" +
            "<wps:txbx><w:txbxContent>" + BalloonParagraph(BalloonRun("Above")) + empty + BalloonParagraph(BalloonRun("Below")) + "</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";
        using WordDocument document = LoadReviewMarkupDocument(BalloonParagraph(box, BalloonRun("Body")));
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        Assert.InRange((bar.Top + bar.Bottom) / 2D, BalloonBaseline(pdf, "Below"), BalloonBaseline(pdf, "Above"));
    }

    [Theory]
    [InlineData("mirrorMargins")]
    [InlineData("evenAndOddHeaders")]
    public void SaveAsPdf_ChangeBarsOfFacingPagesStandInTheOutsideMargin(string setting) {
        string Page(string text) => "<w:p><w:ins w:id=\"5\" " + ReviewMarkupRevision + "><w:r><w:t>" + text + "</w:t></w:r></w:ins></w:p>";
        using var package = new MemoryStream();
        using (WordDocument source = LoadReviewMarkupDocument(Page("First") + "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" + Page("Second"))) source.Save(package);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string settings = ReadReviewMarkupEntry(archive, "word/settings.xml");
            int content = settings.IndexOf('>', settings.IndexOf("<w:settings", StringComparison.Ordinal)) + 1;
            ReplaceReviewMarkupEntry(archive, "word/settings.xml", settings.Insert(content, "<w:" + setting + "/>"));
        }
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        Assert.Equal(576D, Assert.Single(ChangeBars(pdf.GetPage(1))).Left, 0.05D);
        Assert.Equal(36D, Assert.Single(ChangeBars(pdf.GetPage(2))).Left, 0.05D);
    }
}
