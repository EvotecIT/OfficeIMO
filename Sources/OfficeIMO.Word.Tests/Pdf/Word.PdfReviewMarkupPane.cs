using System.IO.Compression;
using System.Text;
using OfficeIMO;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_DrawsCommentsInAMarkupPaneBesideTheScaledPage() {
        using WordDocument document = LoadCommentThreadDocument();

        using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions { WordEdition = WordPdfWordEdition.WordForWindows }, out OfficeConversionReport report);
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "comments-omitted");
        using PdfPigDocument read = PdfPigDocument.Open(pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = read.GetPage(1);
        var words = page.GetWords().ToList();

        // The page shrinks so the text column and the pane fit the paper; the left margin shrinks with it.
        var body = Assert.Single(words, word => word.Text == "Reviewed");
        Assert.InRange(body.BoundingBox.Left, 50D, 60D);
        string paneText = string.Join(" ", words.Where(word => word.BoundingBox.Left > page.Width * 0.6).Select(word => word.Text));
        Assert.Contains("Commented [AS1]: Lead paragraph. Check the figure.", paneText, StringComparison.Ordinal);
        Assert.True(paneText.Contains("Commented [BJ2R1]: Fixed."), paneText);
        double parentTop = words.First(word => word.Text == "[AS1]:").BoundingBox.Top;
        double replyTop = words.First(word => word.Text == "[BJ2R1]:").BoundingBox.Top;
        Assert.True(replyTop < parentTop, "The reply balloon sits below its comment.");
    }

    [Theory]
    [InlineData("secret", true, false)]
    [InlineData(" ", false, false)]
    [InlineData(" ", false, true)]
    public void SaveAsPdf_KeepsTheBalloonOfACommentThatEndsInARunWithoutInk(string text, bool hidden, bool alone) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Reviewed");
        paragraph.AddComment("Check the figure.", "Anna Smith", "AS");
        paragraph.Edit(p => {
            var run = new W.Run(new W.Text(text) { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve });
            if (hidden) run.RunProperties = new W.RunProperties(new W.Vanish());
            W.CommentRangeEnd end = p.GetFirstChild<W.CommentRangeEnd>()!;
            end.InsertBeforeSelf(run);
            if (!alone) return;
            W.CommentRangeStart start = p.GetFirstChild<W.CommentRangeStart>()!;
            start.Remove();
            run.InsertBeforeSelf(start);
        });

        using PdfPigDocument read = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { WordEdition = WordPdfWordEdition.WordForWindows })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));

        Assert.Contains(read.GetPage(1).GetWords(), word => word.Text == "[AS1]:");
    }

    [Theory]
    [InlineData(WordPdfMarkupView.Inline)]
    [InlineData(WordPdfMarkupView.Final)]
    public void SaveAsPdf_OtherMarkupViewsKeepThePageAtFullSize(WordPdfMarkupView view) {
        using WordDocument document = LoadCommentThreadDocument();

        using PdfPigDocument read = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { Markup = view })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var words = read.GetPage(1).GetWords().ToList();

        Assert.InRange(Assert.Single(words, word => word.Text == "Reviewed").BoundingBox.Left, 71D, 73D);
        Assert.DoesNotContain(words, word => word.Text.StartsWith("[AS", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_JoinsChangeBarsUntilUnrevisedTextComesBetween() {
        string Inserted(string text) =>
            "<w:p><w:ins w:id=\"" + text.Length + "\" " + ReviewMarkupRevision + "><w:r><w:t>" + text + "</w:t></w:r></w:ins></w:p>";
        string body = Inserted("One") +
            "<w:p><w:pPr><w:rPr><w:ins w:id=\"90\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr></w:p>" +
            Inserted("Three") + "<w:p><w:r><w:t>Four</w:t></w:r></w:p>" + Inserted("Fifth");

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToList();
        var bars = page.Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle())
            .Where(bounds => bounds.HasValue && bounds.Value.Width < 1.5D && bounds.Value.Right < 72D).Select(bounds => bounds!.Value).ToList();

        Assert.Equal(2, bars.Count);
        double Middle(string text) => Assert.Single(words, word => word.Text == text).BoundingBox.Centroid.Y;
        Assert.Contains(bars, bar => bar.Bottom < Middle("Three") && bar.Top > Middle("One"));
        Assert.Contains(bars, bar => bar.Bottom < Middle("Fifth") && bar.Top > Middle("Fifth"));
        Assert.DoesNotContain(bars, bar => bar.Bottom < Middle("Four") && bar.Top > Middle("Four"));
    }

    [Theory]
    [InlineData(WordPdfWordEdition.WordForMac, "[BJ1R2]:", "[CK1R3]:", "[AS2]:")]
    [InlineData(WordPdfWordEdition.WordForWindows, "[BJ2R1]:", "[CK3R1]:", "[AS4]:")]
    public void SaveAsPdf_NumbersRepliesToRepliesInTheirThread(WordPdfWordEdition edition, string reply, string nested, string next) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Reviewed text with a comment.")
            .AddComment("Check the figure.", "Anna Smith", "AS")
            .AddReply("Which one?", "Bob Jones", "BJ")
            .AddReply("The second.", "Carol King", "CK");
        document.AddParagraph("Another reviewed line.").AddComment("Rephrase.", "Anna Smith", "AS");

        using PdfPigDocument read = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { WordEdition = edition }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var labels = read.GetPage(1).GetWords().Where(word => word.Text.StartsWith("[", StringComparison.Ordinal) && word.Text.EndsWith("]:", StringComparison.Ordinal))
            .OrderByDescending(word => word.BoundingBox.Top).Select(word => word.Text).ToList();

        Assert.Equal(new[] { "[AS1]:", reply, nested, next }, labels);
    }

    [Fact]
    public void SaveAsPdf_ShrinksBalloonsThatWouldOverflowThePane() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("One line with many long comments.");
        string sentences = string.Concat(Enumerable.Repeat("This comment explains the change in some detail. ", 40));
        for (int index = 1; index <= 5; index++) paragraph.AddComment(sentences + "End" + index, "Anna Smith", "AS");

        using PdfPigDocument read = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions()).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = read.GetPage(1);
        var words = page.GetWords().ToList();

        // Down the pane each balloon's label is followed by the end of its own text before the next balloon starts.
        var markers = words.Where(word => word.Text.StartsWith("[AS", StringComparison.Ordinal) || word.Text.StartsWith("End", StringComparison.Ordinal))
            .OrderByDescending(word => word.BoundingBox.Top).ToList();
        Assert.Equal(10, markers.Count);
        Assert.All(markers, word => Assert.InRange(word.BoundingBox.Bottom, 0D, page.Height));
        for (int index = 0; index < markers.Count; index++)
            Assert.Equal(index % 2 == 0, markers[index].Text.StartsWith("[AS", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_ReportsCommentsThePaneDoesNotShow() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Reviewed body text.").AddComment("Shown in the pane.", "Anna Smith", "AS");
        document.PageSetup.Header.AddParagraph("Header text").AddComment("Left out.", "Anna Smith", "AS");

        using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions(), out OfficeConversionReport report);

        var omitted = Assert.Single(report.Diagnostics, item => item.Code == "comments-omitted");
        Assert.StartsWith("1 comment(s)", omitted.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(WordPdfMarkupView.AllMarkup, false)]
    [InlineData(WordPdfMarkupView.Inline, true)]
    [InlineData(WordPdfMarkupView.Final, true)]
    public void SaveAsPdf_SuggestsAllMarkupOnlyWhenAnotherViewHidesComments(WordPdfMarkupView view, bool suggestsAllMarkup) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body text.");
        document.PageSetup.Header.AddParagraph("Header text").AddComment("Header comment.", "Anna Smith", "AS");

        using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions { Markup = view }, out OfficeConversionReport report);

        var omitted = Assert.Single(report.Diagnostics, item => item.Code == "comments-omitted");
        Assert.Equal(suggestsAllMarkup, omitted.Message.IndexOf("set Markup to AllMarkup", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void SaveAsPdf_LeavesOutTheBalloonOfACommentThatEnclosesATableAsWordForMacDoes() {
        const string body =
            "<w:p><w:commentRangeStart w:id=\"1\"/><w:r><w:t>Reviewed</w:t></w:r></w:p>" +
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
            "<w:p><w:r><w:t>After</w:t></w:r><w:commentRangeEnd w:id=\"1\"/><w:r><w:commentReference w:id=\"1\"/></w:r></w:p>";
        const string comments = "<w:comments " + ReviewMarkupWordNamespaces + "><w:comment w:id=\"1\" w:author=\"Anna Smith\" w:initials=\"AS\">" +
            "<w:p><w:r><w:t>Spans the table.</w:t></w:r></w:p></w:comment></w:comments>";
        using WordDocument document = LoadReviewMarkupDocument(body, comments);

        using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions { Markup = WordPdfMarkupView.AllMarkup, WordEdition = WordPdfWordEdition.WordForMac }, out OfficeConversionReport report);
        using PdfPigDocument read = PdfPigDocument.Open(pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var words = read.GetPage(1).GetWords().ToList();

        // Word for Mac draws no balloon for it, so the page keeps its full size and no pane opens.
        Assert.InRange(Assert.Single(words, word => word.Text == "Reviewed").BoundingBox.Left, 71D, 73D);
        Assert.DoesNotContain(words, word => word.Text.StartsWith("[AS", StringComparison.Ordinal));
        // All Markup is already selected, so the diagnostic names the table rather than suggesting that view.
        var omitted = Assert.Single(report.Diagnostics, item => item.Code == "comments-omitted");
        Assert.Contains("cross a table boundary", omitted.Message, StringComparison.Ordinal);
        Assert.DoesNotContain("AllMarkup", omitted.Message, StringComparison.Ordinal);

        // Word for Windows gives it a balloon like any other comment.
        using PdfDocument windows = document.ToPdf(new WordPdfExportOptions { WordEdition = WordPdfWordEdition.WordForWindows }, out OfficeConversionReport windowsReport);
        Assert.DoesNotContain(windowsReport.Diagnostics, item => item.Code == "comments-omitted");
        using PdfPigDocument windowsRead = PdfPigDocument.Open(windows.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Contains(windowsRead.GetPage(1).GetWords(), word => word.Text == "[AS1]:");
    }

    [Theory]
    // The range ends before the text of the next paragraph, between two paragraphs, or after that text.
    [InlineData("<w:p>{start}<w:r><w:t>First</w:t></w:r></w:p><w:p>{end}{mark}<w:r><w:t>Second</w:t></w:r></w:p>", true, false)]
    [InlineData("<w:p>{start}<w:r><w:t>First</w:t></w:r></w:p>{end}<w:p>{mark}<w:r><w:t>Second</w:t></w:r></w:p>", true, false)]
    [InlineData("<w:p>{start}<w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r>{end}{mark}</w:p>", true, true)]
    [InlineData("<w:p>{start}<w:r><w:t>First</w:t></w:r>{end}{mark}</w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>", true, true)]
    // Without its reference mark a comment has no balloon in either edition.
    [InlineData("<w:p>{start}<w:r><w:t>First</w:t></w:r>{end}</w:p>", false, false)]
    public void SaveAsPdf_DrawsTheBalloonsThatEachWordEditionDraws(string body, bool onWindows, bool onMac) {
        body = body.Replace("{start}", "<w:commentRangeStart w:id=\"1\"/>").Replace("{end}", "<w:commentRangeEnd w:id=\"1\"/>")
            .Replace("{mark}", "<w:r><w:commentReference w:id=\"1\"/></w:r>");
        const string comments = "<w:comments " + ReviewMarkupWordNamespaces + "><w:comment w:id=\"1\" w:author=\"Anna Smith\" w:initials=\"AS\">" +
            "<w:p><w:r><w:t>Remark</w:t></w:r></w:p></w:comment></w:comments>";
        using WordDocument document = LoadReviewMarkupDocument(body, comments);

        bool Shows(WordPdfWordEdition edition) {
            using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions { Markup = WordPdfMarkupView.AllMarkup, WordEdition = edition }, out _);
            using PdfPigDocument read = PdfPigDocument.Open(pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            return read.GetPages().SelectMany(page => page.GetWords()).Any(word => word.Text == "Remark");
        }
        Assert.Equal(onWindows, Shows(WordPdfWordEdition.WordForWindows));
        Assert.Equal(onMac, Shows(WordPdfWordEdition.WordForMac));
    }

    [Theory]
    [InlineData(WordPdfMarkupView.AllMarkup)]
    [InlineData(WordPdfMarkupView.Inline)]
    [InlineData(WordPdfMarkupView.Final)]
    public void SaveAsPdf_CountsOnlyOmittedCommentsAsCrossingATable(WordPdfMarkupView view) {
        using WordDocument document = WordDocument.Create();
        WordParagraph reviewed = document.AddParagraph("Reviewed");
        WordComment parent = reviewed.AddComment("Spans the table.", "Anna Smith", "AS");
        document.AddTable(1, 1);
        WordParagraph after = document.AddParagraph("After");
        // The comment's range and mark now end after the table, so Word for Mac draws no balloon for it.
        OfficeXmlNode end = reviewed.ParagraphNode.Child(WordXml.W, "commentRangeEnd");
        OfficeXmlNode reference = end.NextSibling;
        end.Remove();
        reference.Remove();
        after.ParagraphNode.Append(end);
        after.ParagraphNode.Append(reference);
        // A reply with its own range on plain text is still drawn. The markers that share the parent's range
        // are taken out, so the reply keeps only its own.
        WordComment reply = parent.AddReply("Answered here.", "Bob Jones", "BJ");
        RemoveCommentMarkers(reviewed.ParagraphNode, reply.Id!);
        RemoveCommentMarkers(after.ParagraphNode, reply.Id!);
        WordParagraph answered = document.AddParagraph("Answered");
        OfficeXmlNode answeredNode = answered.ParagraphNode;
        OfficeXmlNode start = answeredNode.CreateElement(WordXml.W, "commentRangeStart");
        start.SetAttribute(WordXml.W, "id", reply.Id);
        answeredNode.InsertBefore(start, answeredNode.Child(WordXml.W, "r"));
        OfficeXmlNode replyEnd = answeredNode.Append(answeredNode.CreateElement(WordXml.W, "commentRangeEnd"));
        replyEnd.SetAttribute(WordXml.W, "id", reply.Id);
        OfficeXmlNode referenceRun = answeredNode.Append(answeredNode.CreateElement(WordXml.W, "r"));
        referenceRun.Append(referenceRun.CreateElement(WordXml.W, "commentReference")).SetAttribute(WordXml.W, "id", reply.Id);
        document.PageSetup.Header.AddParagraph("Header text").AddComment("Left out.", "Anna Smith", "AS");

        using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions { Markup = view, WordEdition = WordPdfWordEdition.WordForMac }, out OfficeConversionReport report);

        // Only the parent crosses the table, in every view: All Markup draws the reply, so it is not counted with it.
        var omitted = Assert.Single(report.Diagnostics, item => item.Code == "comments-omitted");
        Assert.Contains(" 1 of them cross a table boundary", omitted.Message, StringComparison.Ordinal);
        if (view == WordPdfMarkupView.AllMarkup) {
            // The parent and the header comment are left out.
            Assert.StartsWith("2 comment(s)", omitted.Message, StringComparison.Ordinal);
            Assert.Contains("comments in headers, footers and notes are left out", omitted.Message, StringComparison.Ordinal);
        } else {
            // No balloon is drawn, and All Markup would show the reply.
            Assert.StartsWith("3 comment(s)", omitted.Message, StringComparison.Ordinal);
            Assert.Contains("set Markup to AllMarkup", omitted.Message, StringComparison.Ordinal);
        }
    }

    private static void RemoveCommentMarkers(OfficeXmlNode paragraph, string id) {
        var markers = new List<OfficeXmlNode>();
        for (OfficeXmlNode child = paragraph.FirstChild; !child.IsNone; child = child.NextSibling) {
            OfficeXmlNode marker = child.Is(WordXml.W, "r") ? child.Child(WordXml.W, "commentReference") : child;
            if (marker.Is(WordXml.W, "commentRangeStart") || marker.Is(WordXml.W, "commentRangeEnd") || marker.Is(WordXml.W, "commentReference")) {
                if (marker.WAttr("id") == id) markers.Add(child);
            }
        }
        foreach (OfficeXmlNode marker in markers) marker.Remove();
    }

    [Fact]
    public void SaveAsPdf_KeepsTheBalloonOfAPointCommentBeforeATable() {
        // A start with its mark but no end is a point comment closed at the mark, so the later table does not drop it.
        const string body =
            "<w:p><w:commentRangeStart w:id=\"1\"/><w:r><w:t>Reviewed</w:t></w:r><w:r><w:commentReference w:id=\"1\"/></w:r></w:p>" +
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
            "<w:p><w:r><w:t>After</w:t></w:r></w:p>";
        const string comments = "<w:comments " + ReviewMarkupWordNamespaces + "><w:comment w:id=\"1\" w:author=\"Anna Smith\" w:initials=\"AS\">" +
            "<w:p><w:r><w:t>Point comment.</w:t></w:r></w:p></w:comment></w:comments>";
        using WordDocument document = LoadReviewMarkupDocument(body, comments);

        using PdfPigDocument read = OpenReviewMarkupPdf(document, WordPdfMarkupView.AllMarkup);

        Assert.Contains(read.GetPage(1).GetWords(), word => word.Text.StartsWith("[AS", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(WordPdfMarkupView.AllMarkup, true, "")]
    [InlineData(WordPdfMarkupView.AllMarkup, true, "hidden")]
    [InlineData(WordPdfMarkupView.AllMarkup, true, "instruction")]
    [InlineData(WordPdfMarkupView.AllMarkup, true, "result")]
    [InlineData(WordPdfMarkupView.AllMarkup, true, "deleted")]
    [InlineData(WordPdfMarkupView.Final, false, "")]
    public void SaveAsPdf_DrawsADeletedCellsBalloonForEachDeletedCell(WordPdfMarkupView view, bool balloon, string before) {
        // The second cellDel sits in the previous properties kept by tcPrChange, so it is the same cell.
        // A hidden first run, or a simple field nested in a field's instruction, isn't drawn, so the balloon
        // anchors at the visible text after it.
        string prefix = before switch {
            "hidden" => "<w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r>",
            "instruction" => "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
                "<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>9</w:t></w:r></w:fldSimple>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>Result</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>",
            _ => ""
        };
        // The field's result shares a run with fldChar separate and is the cell's only text.
        string cellText = before == "deleted"
            ? "<w:del w:id=\"9\" " + ReviewMarkupRevision + "><w:r><w:delText>Cell</w:delText></w:r></w:del>"
            : before == "result"
            ? "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> QUOTE x </w:instrText></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/><w:t>Cell</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
            : "<w:r><w:t>Cell</w:t></w:r>";
        string body =
            "<w:p><w:r><w:t>Reviewed</w:t></w:r></w:p>" +
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:cellDel w:id=\"1\" " + ReviewMarkupRevision + "/>" +
            "<w:tcPrChange w:id=\"2\" " + ReviewMarkupRevision + "><w:tcPr><w:cellDel w:id=\"3\" " + ReviewMarkupRevision + "/></w:tcPr></w:tcPrChange></w:tcPr>" +
            "<w:p>" + prefix +
            cellText + "</w:p></w:tc></w:tr></w:tbl><w:p/>";
        using WordDocument document = LoadReviewMarkupDocument(body);

        using PdfPigDocument read = OpenReviewMarkupPdf(document, view);

        var words = read.GetPage(1).GetWords().ToList();
        Assert.Equal(balloon ? 1 : 0, words.Count(word => word.Text == "Deleted"));
        // The pane narrows the page; without it the text keeps its margin.
        double left = Assert.Single(words, word => word.Text == "Reviewed").BoundingBox.Left;
        if (balloon) Assert.True(left < 71D, $"Expected the page to be scaled for the markup pane, but the text starts at {left}.");
        else Assert.InRange(left, 71D, 73D);
    }

    [Fact]
    public void LoadsRepliesToCommentsWithSeveralParagraphs() {
        using WordDocument document = LoadCommentThreadDocument();

        WordComment parent = Assert.Single(document.Comments, comment => comment.Initials == "AS");
        WordComment reply = Assert.Single(document.Comments, comment => comment.Initials == "BJ");
        Assert.Equal(parent.Id, reply.ParentComment?.Id);
    }

    /// <summary>
    /// A comment with a reply, where the comment has two paragraphs as Word writes them: its reply metadata is
    /// keyed by the paragraph id of the comment's last paragraph.
    /// </summary>
    private static WordDocument LoadCommentThreadDocument() {
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            WordParagraph paragraph = source.AddParagraph("Reviewed text with a comment.");
            paragraph.AddComment("Check the figure.", "Anna Smith", "AS").AddReply("Fixed.", "Bob Jones", "BJ");
            source.Save(package);
        }

        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string comments = ReadReviewMarkupEntry(archive, "word/comments.xml");
            int parent = comments.IndexOf("<w:comment ", StringComparison.Ordinal);
            int firstParagraph = comments.IndexOf("<w:p ", parent, StringComparison.Ordinal);
            Assert.True(firstParagraph > parent);
            ReplaceReviewMarkupEntry(archive, "word/comments.xml", comments.Insert(firstParagraph,
                "<w:p w14:paraId=\"0ABCDEF0\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w:r><w:t>Lead paragraph.</w:t></w:r></w:p>"));
        }

        package.Position = 0;
        return WordDocument.Load(package);
    }
}
