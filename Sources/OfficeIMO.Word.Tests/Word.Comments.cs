using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void RemovedCommentHandleCannotEditItsReplacement() {
            using var document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Review this");
            WordComment removed = paragraph.AddComment("Original", "O", "First comment");
            _ = document.Tables;
            removed.Remove();
            WordComment replacement = paragraph.AddComment("New author", "N", "New comment");

            Assert.Throws<InvalidOperationException>(() => removed.Author = "Wrong author");
            Assert.Equal("New author", replacement.Author);
        }

        [Fact]
        public void CommentRepliesAreAnchoredBesideTheirParentInTheBody() {
            using var stream = new MemoryStream();
            using (WordDocument document = WordDocument.Create(stream)) {
                WordComment root = document.AddParagraph("Paragraph thread").AddComment("Author One", "AO", "Root");
                root.AddReply("Author Two", "AT", "Reply").AddReply("Author One", "AO", "Nested reply");
                WordComment tableRoot = document.AddTable(1, 1).AddComment("Author One", "AO", "Table root");
                tableRoot.AddReply("Author Two", "AT", "Table reply");
                document.Save();
            }

            stream.Position = 0;
            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(stream, false);
            var body = package.MainDocumentPart!.Document!.Body!;
            var comments = package.MainDocumentPart.WordprocessingCommentsPart!.Comments!
                .Elements<DocumentFormat.OpenXml.Wordprocessing.Comment>()
                .ToDictionary(comment => comment.InnerText, comment => comment.Id!.Value!);
            Assert.Equal(5, comments.Count);

            // Word drops a comment that has no range and reference in a story, so every reply needs its own markers.
            foreach (string id in comments.Values) {
                Assert.Single(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.CommentRangeStart>(), marker => marker.Id!.Value == id);
                Assert.Single(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd>(), marker => marker.Id!.Value == id);
                Assert.Single(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.CommentReference>(), marker => marker.Id!.Value == id);
            }

            var paragraph = body.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().First();
            List<string> paragraphStarts = paragraph
                .Elements<DocumentFormat.OpenXml.Wordprocessing.CommentRangeStart>().Select(marker => marker.Id!.Value!).ToList();
            Assert.Equal(new[] { comments["Root"], comments["Reply"], comments["Nested reply"] }, paragraphStarts);

            // A reply ends exactly where its parent ends, so it never covers content outside the parent's range.
            var rootEnd = paragraph.Elements<DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd>().Single(marker => marker.Id!.Value == comments["Root"]);
            var replyEnd = Assert.IsType<DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd>(rootEnd.NextSibling());
            Assert.Equal(comments["Reply"], replyEnd.Id!.Value);
            Assert.Equal(comments["Nested reply"], Assert.IsType<DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd>(replyEnd.NextSibling()).Id!.Value);
        }

        [Fact]
        public void Test_AddReadRemoveComment() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_AddReadRemoveComment.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Paragraph");
                document.Paragraphs[0].AddComment("John Doe", "JD", "Sample comment");
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "Test_AddReadRemoveComment.docx"))) {
                Assert.True(document.Comments.Count == 1);
                var comment = document.Comments.First();
                comment.Remove();
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "Test_AddReadRemoveComment.docx"))) {
                Assert.True(document.Comments.Count == 0);
            }
        }

        [Fact]
        public void Test_RemoveAllCommentsMethod() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_RemoveAllComments.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Paragraph");
                document.Paragraphs[0].AddComment("John Doe", "JD", "First");
                document.Paragraphs[0].AddComment("John Doe", "JD", "Second");
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "Test_RemoveAllComments.docx"))) {
                Assert.Equal(2, document.Comments.Count);
                document.RemoveAllComments();
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "Test_RemoveAllComments.docx"))) {
                Assert.Empty(document.Comments);
            }
        }

    }
}
