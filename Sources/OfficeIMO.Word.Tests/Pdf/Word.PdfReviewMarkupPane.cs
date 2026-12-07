using System.IO.Compression;
using System.Text;
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_DrawsCommentsInAMarkupPaneBesideTheScaledPage() {
        using WordDocument document = LoadCommentThreadDocument();

        using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions(), out OfficeConversionReport report);
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "comments-omitted");
        using PdfPigDocument read = PdfPigDocument.Open(pdf.ToBytes(new PdfSaveOptions { AllowLoss = true }));
        var page = read.GetPage(1);
        var words = page.GetWords().ToList();

        // The page shrinks so the text column and the pane fit the paper; the left margin shrinks with it.
        var body = Assert.Single(words, word => word.Text == "Reviewed");
        Assert.InRange(body.BoundingBox.Left, 50D, 60D);
        string paneText = string.Join(" ", words.Where(word => word.BoundingBox.Left > page.Width * 0.6).Select(word => word.Text));
        Assert.Contains("Commented [AS1]: Lead paragraph. Check the figure.", paneText, StringComparison.Ordinal);
        Assert.True(paneText.Contains("Commented [BJ1R2]: Fixed."), paneText);
        double parentTop = words.First(word => word.Text == "[AS1]:").BoundingBox.Top;
        double replyTop = words.First(word => word.Text == "[BJ1R2]:").BoundingBox.Top;
        Assert.True(replyTop < parentTop, "The reply balloon sits below its comment.");
    }

    [Theory]
    [InlineData(WordPdfMarkupView.Inline)]
    [InlineData(WordPdfMarkupView.Final)]
    public void SaveAsPdf_OtherMarkupViewsKeepThePageAtFullSize(WordPdfMarkupView view) {
        using WordDocument document = LoadCommentThreadDocument();

        using PdfPigDocument read = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { Markup = view })
            .ToBytes(new PdfSaveOptions { AllowLoss = true }));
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
            paragraph.AddComment("Anna Smith", "AS", "Check the figure.").AddReply("Bob Jones", "BJ", "Fixed.");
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
