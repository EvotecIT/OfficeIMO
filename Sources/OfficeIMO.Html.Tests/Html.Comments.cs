using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public class HtmlComments {
        [Fact]
        public void WordToHtml_Comments_AreOptIn() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Commented paragraph");
            paragraph.AddComment("Jane Doe", "JD", "Review note");

            string html = doc.ToHtml();

            Assert.DoesNotContain("class=\"comments\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Review note", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToHtml_Comments_ExportLinkedReferencesAndReplies() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Commented paragraph");
            paragraph.AddComment("Jane Doe", "JD", "Review note");
            var comment = Assert.Single(doc.Comments);
            comment.AddReply("Alex Roe", "AR", "Reply note");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeComments = true });

            Assert.Contains("href=\"#comment1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("id=\"commentref1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("class=\"comments\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-author=\"Jane Doe\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-initials=\"JD\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Review note", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("class=\"comment-replies\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("id=\"comment1-reply1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-author=\"Alex Roe\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Reply note", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToHtml_CommentReplyKeepsThreadWhenParentReferenceIsRemoved() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Commented paragraph");
            paragraph.AddComment("Jane Doe", "JD", "Review note");
            Assert.Single(doc.Comments).AddReply("Alex Roe", "AR", "Reply note");
            // The runs are the text, the parent's reference and the reply's reference; drop the parent's reference.
            paragraph.GetRuns().ElementAt(1).Remove();
            Assert.Equal(2, doc.Comments.Count);

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeComments = true });

            Assert.Single(System.Text.RegularExpressions.Regex.Matches(html, "id=\"commentref1\"").Cast<System.Text.RegularExpressions.Match>());
            Assert.DoesNotContain("commentref2", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Review note", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("id=\"comment1-reply1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Reply note", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToHtml_CommentThreadIsAnchoredOnceWhenReplyReferenceComesFirst() {
            using var stream = new MemoryStream();
            using (var source = WordDocument.Create()) {
                source.AddParagraph("Commented paragraph").AddComment("Jane Doe", "JD", "Review note");
                Assert.Single(source.Comments).AddReply("Alex Roe", "AR", "Reply note");
                source.Save(stream);
            }

            // Move the root's reference run after the reply's, so the reply reference is met first.
            stream.Position = 0;
            using (var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(stream, true)) {
                var references = package.MainDocumentPart!.Document!.Body!
                    .Descendants<DocumentFormat.OpenXml.Wordprocessing.CommentReference>().ToList();
                Assert.Equal(2, references.Count);
                var rootRun = references[0].Parent!;
                var replyRun = references[1].Parent!;
                rootRun.Remove();
                replyRun.InsertAfterSelf(rootRun);
            }

            stream.Position = 0;
            using var doc = WordDocument.Load(stream);
            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeComments = true });

            Assert.Single(System.Text.RegularExpressions.Regex.Matches(html, "id=\"commentref1\"").Cast<System.Text.RegularExpressions.Match>());
            Assert.DoesNotContain("commentref2", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("id=\"comment1-reply1\"", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Reply note", html, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void WordToHtml_Comments_RoundTripAsNativeComments() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Commented paragraph");
            paragraph.AddComment("Jane Doe", "JD", "Review note");
            var comment = Assert.Single(doc.Comments);
            comment.AddReply("Alex Roe", "AR", "Reply note");

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeComments = true });

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            Assert.DoesNotContain(roundTrip.Paragraphs.Select(paragraph => paragraph.Text), text => text.Contains("Review note", StringComparison.OrdinalIgnoreCase));
            var rootComment = Assert.Single(roundTrip.Comments, comment => string.IsNullOrEmpty(comment.ParentParaId));
            Assert.Equal("Jane Doe", rootComment.Author);
            Assert.Equal("JD", rootComment.Initials);
            Assert.Equal("Review note", rootComment.Text);
            var reply = Assert.Single(rootComment.Replies);
            Assert.Equal("Alex Roe", reply.Author);
            Assert.Equal("AR", reply.Initials);
            Assert.Equal("Reply note", reply.Text);
        }

        [Fact]
        public void WordToHtml_Comments_RoundTripPreservesDates() {
            var commentDate = new DateTime(2026, 6, 4, 12, 34, 56, DateTimeKind.Utc);
            var replyDate = new DateTime(2026, 6, 4, 13, 15, 0, DateTimeKind.Utc);
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph("Commented paragraph");
            paragraph.AddComment("Jane Doe", "JD", "Review note");
            var comment = Assert.Single(doc.Comments);
            comment.DateTime = commentDate;
            var reply = comment.AddReply("Alex Roe", "AR", "Reply note");
            reply.DateTime = replyDate;

            string html = doc.ToHtml(new WordHtmlExportOptions { IncludeComments = true });

            using var roundTrip = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

            var rootComment = Assert.Single(roundTrip.Comments, comment => string.IsNullOrEmpty(comment.ParentParaId));
            var rootReply = Assert.Single(rootComment.Replies);
            Assert.Equal(commentDate, rootComment.DateTime);
            Assert.Equal(replyDate, rootReply.DateTime);
        }

        [Fact]
        public void HtmlToWord_RawHtmlComments_CanImportAsNativeWordComments() {
            var options = new HtmlWordExportOptions {
                ImportHtmlComments = true,
                HtmlCommentAuthor = "HTML Reviewer",
                HtmlCommentInitials = "HR"
            };
            string html = "<p>Visible <!-- reviewer note -->text.</p>";

            HtmlToWordResult conversion = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(options);

            using var doc = conversion.Value;

            Assert.Equal("Visible text.", string.Concat(doc.Paragraphs.Select(paragraph => paragraph.Text)));
            Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic => diagnostic.Code == "html-comment-skipped");
            var comment = Assert.Single(doc.Comments);
            Assert.Equal("HTML Reviewer", comment.Author);
            Assert.Equal("HR", comment.Initials);
            Assert.Equal("reviewer note", comment.Text);

            using var stream = new System.IO.MemoryStream(doc.ToBytes());
            using var loaded = WordDocument.Load(stream);
            var loadedComment = Assert.Single(loaded.Comments);
            Assert.Equal("HTML Reviewer", loadedComment.Author);
            Assert.Equal("HR", loadedComment.Initials);
            Assert.Equal("reviewer note", loadedComment.Text);

            string roundTrip = loaded.ToHtml(new WordHtmlExportOptions { IncludeComments = true });
            Assert.Contains("class=\"comments\"", roundTrip, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-author=\"HTML Reviewer\"", roundTrip, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("data-initials=\"HR\"", roundTrip, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("reviewer note", roundTrip, StringComparison.OrdinalIgnoreCase);
        }
    }
}
