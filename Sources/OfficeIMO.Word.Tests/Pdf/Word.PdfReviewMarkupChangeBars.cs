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
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        Assert.Equal(changed.Split(' '), new[] { "One", "Two", "Three" }.Where(word => BalloonBaseline(pdf, word) is var y && y > bar.Bottom && y < bar.Top));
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

    [Theory]
    [InlineData(true, 1)]
    [InlineData(false, 2)]
    public void SaveAsPdf_ChangeBarsJoinOverInsertedTableRows(bool rowsInserted, int bars) {
        string inserted = "<w:ins w:id=\"5\" " + ReviewMarkupRevision;
        string Row(string text) => "<w:tr><w:trPr>" + (rowsInserted ? inserted + "/>" : "") + "</w:trPr><w:tc><w:tcPr><w:tcMar><w:top w:w=\"200\" w:type=\"dxa\"/><w:bottom w:w=\"200\" w:type=\"dxa\"/></w:tcMar></w:tcPr>" +
            BalloonParagraph(rowsInserted ? BalloonRun(text) : inserted + ">" + BalloonRun(text) + "</w:ins>") + "</w:tc></w:tr>";
        using WordDocument document = LoadReviewMarkupDocument("<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" + Row("One") + Row("Two") + "</w:tbl>" + BalloonParagraph());
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        Assert.Equal(bars, ChangeBars(pdf.GetPage(1)).Count);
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
