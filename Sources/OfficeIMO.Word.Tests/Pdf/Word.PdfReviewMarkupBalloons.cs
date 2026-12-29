using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfRectangle = UglyToad.PdfPig.Core.PdfRectangle;

namespace OfficeIMO.Tests;

// Where the comment balloons, their lines and the pane stand. Expected places come from Word's own PDF export.
public partial class Word {
    private const string CommentStart = "<w:commentRangeStart w:id=\"1\"/>";
    private const string CommentEnd = "<w:commentRangeEnd w:id=\"1\"/>";
    private const string CommentMark = "<w:r><w:commentReference w:id=\"1\"/></w:r>";

    private static string BalloonParagraph(params string[] parts) => "<w:p>" + string.Concat(parts) + "</w:p>";

    private static string BalloonRun(string text, string properties = "") => "<w:r><w:rPr>" + properties + "</w:rPr><w:t xml:space=\"preserve\">" + text + "</w:t></w:r>";

    private static string BalloonComment(int id, string text, string properties = "") =>
        "<w:comment w:id=\"" + id + "\" w:author=\"Anna Smith\" w:initials=\"AS\">" +
        string.Concat(text.Split('|').Select(line => "<w:p><w:pPr>" + properties + "</w:pPr><w:r><w:t>" + line + "</w:t></w:r></w:p>")) + "</w:comment>";

    private static PdfPigDocument RenderBalloons(string body, string comments, WordPdfWordEdition edition = WordPdfWordEdition.WordForWindows, string? section = null, bool onWordsGrid = false) {
        using WordDocument document = LoadReviewMarkupDocument(body, "<w:comments " + ReviewMarkupWordNamespaces + ">" + comments + "</w:comments>", sectionXml: section);
        var options = new WordPdfExportOptions { Markup = WordPdfMarkupView.AllMarkup, WordEdition = edition };
        if (onWordsGrid) {
            options.UseExactPlacement = false;
            options.PdfOptions = WordPdfTestFonts.CreateOptions();
        }
        return PdfPigDocument.Open(document.ToPdf(options)
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    private static double BalloonBaseline(PdfPigDocument pdf, string text) =>
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;

    [Theory]
    [InlineData(WordPdfWordEdition.WordForWindows, 612D, 792D, 72D, 95.4D, 195.2D)]
    [InlineData(WordPdfWordEdition.WordForMac, 612D, 792D, 72D, 99.84D, 192.1D)]
    [InlineData(WordPdfWordEdition.WordForMac, 792D, 612D, 36D, 71.76D, 197.25D)]
    public void SaveAsPdf_CentersThePageBesideTheMarkupPane(WordPdfWordEdition edition, double width, double height, double right, double top, double paneWidth) {
        string section = $"<w:pgSz w:w=\"{width * 20:0}\" w:h=\"{height * 20:0}\"/><w:pgMar w:top=\"1440\" w:right=\"{right * 20:0}\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        using PdfPigDocument pdf = RenderBalloons(BalloonParagraph(CommentStart, BalloonRun("Reviewed"), CommentEnd, CommentMark), BalloonComment(1, "Check"), edition, section);

        var pane = pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()).Where(box => box.HasValue).Select(box => box!.Value).OrderByDescending(box => box.Height).First();
        Assert.Equal(top, height - pane.Top, 0.05D);
        Assert.Equal(paneWidth, pane.Width, 0.1D);
    }

    // A comment on text that page breaks split has one balloon, on the page where that text ends.
    [Theory]
    [InlineData("<w:t>One</w:t>{0}<w:t>Two</w:t>", 2)]
    [InlineData("{0}<w:t>Two</w:t>", 2)]
    [InlineData("<w:t>One</w:t>{0}<w:t>Two</w:t>{0}<w:t>Three</w:t>", 3)]
    public void SaveAsPdf_CommentOnTextWithAPageBreakHasOneBalloon(string text, int page) {
        using PdfPigDocument pdf = RenderBalloons(BalloonParagraph(BalloonRun("Start "), CommentStart, "<w:r>" + string.Format(text, "<w:br w:type=\"page\"/>") + "</w:r>",
            CommentEnd, CommentMark, BalloonRun(" end")), BalloonComment(1, "Check"));
        Assert.Equal(new[] { page }, pdf.GetPages().Where(item => item.GetWords().Any(word => word.Text == "Check")).Select(item => item.Number));
    }

    // A balloon lies beside the full-size page, on paper that the shrunk page leaves free, so nothing is lost.
    [Theory]
    [InlineData(WordPdfWordEdition.WordForWindows)]
    [InlineData(WordPdfWordEdition.WordForMac)]
    public void SaveAsPdf_BalloonsBesideAShrunkPageAreNotReportedAsClipped(WordPdfWordEdition edition) {
        using WordDocument document = LoadReviewMarkupDocument(BalloonParagraph(CommentStart, BalloonRun("Reviewed"), CommentEnd, CommentMark),
            "<w:comments " + ReviewMarkupWordNamespaces + ">" + BalloonComment(1, "Check") + "</w:comments>");
        OfficeConversionReport? report = null;
        document.ToPdf(new WordPdfExportOptions { Markup = WordPdfMarkupView.AllMarkup, WordEdition = edition })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value });

        Assert.DoesNotContain(report!.Diagnostics, diagnostic => diagnostic.Code.Contains("page-bounds", StringComparison.Ordinal));
    }

    // Word for Windows keeps the thinnest line it has at every page scale; Word for Mac shrinks the line with the page.
    [Theory]
    [InlineData(WordPdfWordEdition.WordForWindows, .14D, .14D)]
    [InlineData(WordPdfWordEdition.WordForMac, .179D, .538D)]
    public void SaveAsPdf_DashesTheLineToABalloonLikeWord(WordPdfWordEdition edition, double width, double dash) {
        using PdfPigDocument pdf = RenderBalloons(BalloonParagraph(CommentStart, BalloonRun("Reviewed"), CommentEnd, CommentMark), BalloonComment(1, "Check"), edition);

        // The line is written before the page is shrunk. The pane is as high as the page, so its height gives the scale.
        double scale = pdf.GetPage(1).Paths.Max(path => path.GetBoundingRectangle()?.Height ?? 0D) / pdf.GetPage(1).Height;
        Assert.InRange(scale, .7D, .8D);
        var dashed = pdf.GetPage(1).Paths.Where(path => path.LineDashPattern is { } pattern && pattern.Array.Count > 0).ToList();
        Assert.NotEmpty(dashed);
        Assert.All(dashed, path => {
            Assert.Equal(width, (double)path.LineWidth * scale, .002D);
            Assert.All(path.LineDashPattern!.Value.Array, length => Assert.Equal(dash, (double)length * scale, .004D));
        });
    }

    private const string BalloonLine = "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>";
    private const string BalloonArial = "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"20\"/>";

    // Word lays out the page and its balloons at full size and shrinks them to 455/600. Each position, font size and letter's width is
    // rounded to 0.024 points after that. The numbers are those of Word's own PDF.
    [Fact]
    public void SaveAsPdf_RoundsAShrunkPageAfterItIsScaled() {
        using PdfPigDocument pdf = RenderBalloons(
            BalloonParagraph(BalloonLine, CommentStart, BalloonRun("A" + new string('m', 30) + "B", BalloonArial), CommentEnd, CommentMark) +
            BalloonParagraph(BalloonLine, BalloonRun("C", BalloonArial)) + BalloonParagraph(BalloonLine, BalloonRun("D", BalloonArial + "<w:u w:val=\"single\"/>")),
            BalloonComment(1, "Check").Replace("<w:r>", "<w:r><w:rPr>" + BalloonArial + "</w:rPr>"), onWordsGrid: true);

        var page = pdf.GetPage(1);
        var letters = page.Letters.ToList();
        var end = letters[letters.FindIndex(letter => letter.Value == "m") + 30];
        var next = letters.First(letter => letter.Value == "C");
        var balloon = Assert.Single(page.GetWords(), word => word.Text == "Check").Letters[0];
        Assert.Equal("B", end.Value);
        Assert.Equal(7.54D, end.PointSize, 2);
        Assert.Equal(6.82D, balloon.PointSize, 2);
        Assert.Equal(249.09D, end.StartBaseLine.X, 0.02D);
        Assert.Equal(157.13D, page.Height - end.StartBaseLine.Y, 0.006D);
        Assert.Equal(165.86D, page.Height - next.StartBaseLine.Y, 0.006D);
        Assert.Equal(159.12D, page.Height - balloon.StartBaseLine.Y, 0.006D);
        double start = letters.First(letter => letter.Value == "D").StartBaseLine.X;
        var underline = Assert.Single(page.Paths, path => path.IsStroked && path.GetBoundingRectangle() is { } box && Math.Abs(box.Left - start) < 0.1D && box.Width is > 5D and < 6D);
        Assert.Equal(175.594D, page.Height - underline.GetBoundingRectangle()!.Value.Top, 0.02D);
    }

    [Fact]
    public void SaveAsPdf_StacksBalloonsAtTheDistanceWordKeeps() {
        const string Times = "<w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\"/></w:rPr>";
        int[] ids = Enumerable.Range(1, 15).ToArray();
        using PdfPigDocument pdf = RenderBalloons(
            BalloonParagraph(new[] { BalloonLine }.Concat(ids.Select(id => $"<w:commentRangeStart w:id=\"{id}\"/>" + BalloonRun("x", BalloonArial) +
                $"<w:commentRangeEnd w:id=\"{id}\"/><w:r><w:commentReference w:id=\"{id}\"/></w:r>")).ToArray()),
            string.Concat(ids.Select(id => $"<w:comment w:id=\"{id}\" w:author=\"Anna Smith\" w:initials=\"AS\"><w:p>" +
                BalloonLine.Replace("</w:pPr>", Times + "</w:pPr>") + $"<w:r>{Times}<w:t>Note{(char)('A' + id - 1)}</w:t></w:r></w:p></w:comment>")), onWordsGrid: true);

        Assert.Equal(341.33D - 159.12D, BalloonBaseline(pdf, "NoteA") - BalloonBaseline(pdf, "NoteO"), 0.1D);
    }

    [Theory]
    [InlineData("paragraphs")]
    [InlineData("table")]
    [InlineData("mark")]
    [InlineData("start")]
    [InlineData("startMac")]
    [InlineData("textBox")]
    [InlineData("behindTextBox")]
    [InlineData("ruby")]
    [InlineData("space")]
    public void SaveAsPdf_HangsABalloonFromTheEndOfItsComment(string scenario) {
        string other = BalloonParagraph(BalloonRun("Other"));
        string body = scenario switch {
            "paragraphs" => BalloonParagraph(CommentStart, BalloonRun("Other")) + BalloonParagraph(BalloonRun("Target"), CommentEnd, CommentMark),
            // A comment that ends right behind a table hangs from its start.
            "table" => BalloonParagraph(BalloonRun("Before")) + BalloonParagraph(CommentStart, BalloonRun("Target")) +
                "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>" + other + "</w:tc></w:tr></w:tbl>" + CommentEnd +
                BalloonParagraph(CommentMark, BalloonRun("After")),
            // The mark of an empty paragraph holds a balloon too.
            "mark" => BalloonParagraph(CommentStart, BalloonRun("Other")) + "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>" +
                BalloonParagraph(BalloonRun("Target")) + "</w:tc></w:tr></w:tbl>" + BalloonParagraph("<w:r><w:commentReference w:id=\"2\"/></w:r>", CommentEnd, CommentMark) + BalloonParagraph(BalloonRun("After")),
            // A comment without text at the start of a paragraph ends with the paragraph before it, for Mac with its own.
            "start" => BalloonParagraph(BalloonRun("Target")) + BalloonParagraph(CommentMark, BalloonRun("After")),
            // A text box anchored in the commented paragraph does not end it.
            "textBox" => BalloonParagraph(CommentStart, BalloonRun("Target"), BalloonTextBox("Boxed"), CommentEnd, CommentMark) + other,
            "behindTextBox" => other + BalloonParagraph(CommentStart, BalloonTextBox("Boxed"), BalloonRun("Target"), CommentEnd, CommentMark) + BalloonParagraph(BalloonRun("After")),
            // A commented space is laid out with the word behind it.
            "space" => other + BalloonParagraph(CommentStart, BalloonRun(" "), CommentEnd, CommentMark, BalloonRun("Target")),
            // The guide above ruby text is not drawn, so it holds no balloon.
            "ruby" => BalloonParagraph(BalloonRun("Before")) + BalloonParagraph(CommentStart, RubyRun(BalloonRun("Target"))) +
                "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>" + other + "</w:tc></w:tr></w:tbl>" + CommentEnd +
                BalloonParagraph(CommentMark, BalloonRun("After")),
            _ => BalloonParagraph(BalloonRun("Other")) + BalloonParagraph(CommentMark, BalloonRun("Target"))
        };

        using PdfPigDocument pdf = RenderBalloons(body, BalloonComment(1, "Check"), scenario == "startMac" ? WordPdfWordEdition.WordForMac : WordPdfWordEdition.WordForWindows);

        double expected = scenario == "mark" ? (BalloonBaseline(pdf, "Target") + BalloonBaseline(pdf, "After")) / 2D : BalloonBaseline(pdf, "Target");
        Assert.Equal(expected, BalloonBaseline(pdf, "[AS1]:"), 3D);
    }

    private static string BalloonTextBox(string text) =>
        "<w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:200pt;margin-top:200pt;width:120pt;height:40pt;z-index:1\">" +
        "<v:textbox><w:txbxContent><w:p>" + BalloonRun(text) + "</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>";

    // A legacy check box has no text of its own; Word still hangs a comment from it and marks its lines as changed.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_LegacyCheckBoxHoldsItsCommentAndChangeBar(bool inTable) {
        const string box = "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:enabled/><w:checkBox><w:sizeAuto/><w:default w:val=\"1\"/></w:checkBox></w:ffData></w:fldChar></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        const string single = "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/>";
        string Line(string content, string properties = "") => BalloonParagraph("<w:pPr>" + single + properties + "</w:pPr>", content);
        string content = Line(BalloonRun("Upper")) +
            Line(CommentStart + box + CommentEnd + CommentMark, "<w:pPrChange w:id=\"5\" " + ReviewMarkupRevision + "><w:pPr/></w:pPrChange>") + Line(BalloonRun("Lower"));
        if (inTable) content = "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>" + content + "</w:tc></w:tr></w:tbl><w:p/>";

        using PdfPigDocument pdf = RenderBalloons(content, BalloonComment(1, "Check"));

        double upper = BalloonBaseline(pdf, "Upper"), lower = BalloonBaseline(pdf, "Lower");
        Assert.Equal((upper + lower) / 2D, BalloonBaseline(pdf, "[AS1]:"), 3D);
        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        Assert.InRange(bar.Bottom, lower, upper);
        Assert.InRange(bar.Top, lower, upper);
    }

    [Fact]
    public void SaveAsPdf_CommentAtTheEndOfAFormattedParagraphAddsNoChangeBar() {
        const string changed = "<w:pPr><w:jc w:val=\"left\"/><w:pPrChange w:id=\"5\" " + ReviewMarkupRevision + "><w:pPr/></w:pPrChange></w:pPr>";
        string text = string.Join(" ", Enumerable.Repeat("word", 60)) + " Last";
        using PdfPigDocument pdf = RenderBalloons(BalloonParagraph(changed, CommentStart, BalloonRun("First " + text), CommentEnd, CommentMark), BalloonComment(1, "Check"));

        double first = BalloonBaseline(pdf, "First");
        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        Assert.InRange(first, bar.Bottom, bar.Top);
        Assert.True(BalloonBaseline(pdf, "Last") < bar.Bottom);
    }

    [Fact]
    public void SaveAsPdf_SetsBalloonTextSingleSpacedInItsFont() {
        const string single = "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>";
        using PdfPigDocument pdf = RenderBalloons(BalloonParagraph(single, CommentStart, BalloonRun("Upper"), CommentEnd, CommentMark) + BalloonParagraph(single, BalloonRun("Lower")),
            BalloonComment(1, "First|Second|Third", "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"480\" w:lineRule=\"auto\"/>"));

        double Pitch(string line, string next) =>
            (BalloonBaseline(pdf, line) - BalloonBaseline(pdf, next)) / Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == line).Letters[0].PointSize;
        Assert.Equal(Pitch("Upper", "Lower"), Pitch("Second", "Third"), 0.01D);
    }

    [Fact]
    public void SaveAsPdf_NumbersCommentsInTheOrderOfTheirMarks() {
        string Mark(int id) => "<w:commentRangeEnd w:id=\"" + id + "\"/><w:r><w:commentReference w:id=\"" + id + "\"/></w:r>";
        using PdfPigDocument pdf = RenderBalloons(BalloonParagraph("<w:commentRangeStart w:id=\"1\"/><w:commentRangeStart w:id=\"2\"/>", BalloonRun("Reviewed"), Mark(2), Mark(1)),
            BalloonComment(1, "Outer") + BalloonComment(2, "Inner"));

        var words = pdf.GetPage(1).GetWords().Select(word => word.Text).ToList();
        Assert.Equal("[AS1]:", words[words.IndexOf("Inner") - 1]);
        Assert.Equal("[AS2]:", words[words.IndexOf("Outer") - 1]);
    }

    [Fact]
    public void SaveAsPdf_CountsACommentWordForMacDrawsNoBalloonFor() {
        const string body = CommentStart + "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
        using PdfPigDocument pdf = RenderBalloons(body + BalloonParagraph(BalloonRun("Between"), CommentEnd, CommentMark, BalloonRun("Reviewed"), "<w:r><w:commentReference w:id=\"2\"/></w:r>"),
            BalloonComment(1, "Encloses") + BalloonComment(2, "Follows"), WordPdfWordEdition.WordForMac);

        Assert.Equal("[AS2]:", Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text.StartsWith("[AS", StringComparison.Ordinal)).Text);
    }
}
