using System.Text;
using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests {
    public class HtmlCommentRanges {
        private static readonly WordHtmlExportOptions CommentsAndNotes = new() {
            IncludeComments = true,
            IncludeFootnotes = true,
            IncludeEndnotes = true
        };

        /// <summary>The text between the document's comment range markers, in document order.</summary>
        private static string CommentedText(WordDocument document) {
            var text = new StringBuilder();
            bool inside = false;
            foreach (var element in WordPartXml.Body(document).Descendants()) {
                if (element is W.CommentRangeStart) inside = true;
                else if (element is W.CommentRangeEnd) inside = false;
                else if (inside && element is W.Text run) text.Append(run.Text);
            }
            return text.ToString();
        }

        private static IElement[] Marks(string html) =>
            new HtmlParser().ParseDocument(html).QuerySelectorAll("mark.word-comment").ToArray();

        [Fact]
        public void WordToHtml_CommentRange_HighlightsOnlyTheCommentedText() {
            using var document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Before commented after");
            paragraph.GetRange(7, 9).AddComment("Review note", "Jane Doe", "JD");

            string html = document.ToHtml(CommentsAndNotes);

            IElement mark = Assert.Single(Marks(html));
            Assert.Equal("commented", mark.TextContent);
            Assert.Equal(Assert.Single(document.Comments).Id, mark.GetAttribute("data-word-comment-id"));
            IElement reference = new HtmlParser().ParseDocument(html).QuerySelector("a[href='#comment1']")!;
            Assert.Equal(mark.GetAttribute("data-word-comment-id"), reference.GetAttribute("data-word-comment-id"));
        }

        [Fact]
        public void WordToHtml_CommentRange_ReplyMarksTheThreadOnce() {
            using var document = WordDocument.Create();
            document.AddParagraph("Commented paragraph").AddComment("Review note", "Jane Doe", "JD");
            Assert.Single(document.Comments).AddReply("Reply note", "Alex Roe", "AR");

            IElement mark = Assert.Single(Marks(document.ToHtml(CommentsAndNotes)));

            Assert.Equal(document.Comments[0].Id, mark.GetAttribute("data-word-comment-id"));
        }

        [Fact]
        public void WordToHtml_CommentRange_IsNotMarkedWithoutComments() {
            using var document = WordDocument.Create();
            document.AddParagraph("Before commented after").GetRange(7, 9).AddComment("Review note", "Jane Doe", "JD");

            Assert.Empty(Marks(document.ToHtml()));
        }

        [Fact]
        public void WordToHtml_CommentRange_RoundTripsAsTheCommentsRange() {
            using var document = WordDocument.Create();
            document.AddParagraph("Before commented after").GetRange(7, 9).AddComment("Review note", "Jane Doe", "JD");

            string html = document.ToHtml(CommentsAndNotes);
            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ToWord();

            WordComment comment = Assert.Single(roundTrip.Comments);
            Assert.Equal("Review note", comment.Text);
            Assert.Equal("commented", CommentedText(roundTrip));
            WordParagraph paragraph = Assert.Single(roundTrip.Paragraphs, _ => _.Text.Contains("commented"));
            Assert.Null(paragraph.GetRuns().FirstOrDefault(_ => _.Text.Contains("commented"))?.Highlight);
        }

        // A reply whose own range ends first leaves the rest of the thread's range marked.
        [Fact]
        public void WordToHtml_CommentRange_ReplyEndingFirstKeepsTheThreadOpen() {
            using var document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("A ");
            paragraph.AddText("B ");
            paragraph.AddText("C");
            paragraph.GetRange(0, 5).AddComment("Review note", "Jane Doe", "JD");
            WordComment reply = Assert.Single(document.Comments).AddReply("Reply note", "Alex Roe", "AR");
            string rootId = document.Comments[0].Id!;
            WordPartXml.EditBody(document, body => {
                foreach (var marker in body.Descendants<W.CommentRangeStart>().Where(_ => _.Id == reply.Id).ToList()) marker.Remove();
                foreach (var marker in body.Descendants<W.CommentRangeEnd>().Where(_ => _.Id == reply.Id).ToList()) marker.Remove();
                W.Run middle = body.Descendants<W.Run>().Single(_ => _.InnerText == "B ");
                middle.InsertBeforeSelf(new W.CommentRangeStart { Id = reply.Id });
                middle.InsertAfterSelf(new W.CommentRangeEnd { Id = reply.Id });
            });

            IElement[] marks = Marks(document.ToHtml(CommentsAndNotes));

            Assert.Equal("A B C", string.Concat(marks.Select(_ => _.TextContent)));
            Assert.All(marks, _ => Assert.Equal(rootId, _.GetAttribute("data-word-comment-id")));
        }

        // A plain paragraph in the middle of a comment range is marked like the paragraphs around it.
        [Fact]
        public void WordToHtml_CommentRange_MarksPlainParagraphsInside() {
            using var document = WordDocument.Create();
            WordParagraph first = document.AddParagraph("First line");
            document.AddParagraph("Middle");
            WordParagraph last = document.AddParagraph("Last line");
            first.GetRange(6, 4).ExtendTo(last.GetRange(0, 4)).AddComment("Spans three paragraphs", "Jane Doe", "JD");

            string html = document.ToHtml(CommentsAndNotes);

            Assert.Equal(new[] { "line", "Middle", "Last" }, Marks(html).Select(_ => _.TextContent).ToArray());
        }

        // A code paragraph in the middle of a comment range stays preformatted, so its spaces survive.
        [Fact]
        public void WordToHtml_CommentRange_KeepsCodeParagraphsInsidePreformatted() {
            using var document = WordDocument.Create();
            WordParagraph first = document.AddParagraph("First line");
            document.AddParagraph("  x  y").StyleId("Code");
            WordParagraph last = document.AddParagraph("Last line");
            first.GetRange(6, 4).ExtendTo(last.GetRange(0, 4)).AddComment("Spans three paragraphs", "Jane Doe", "JD");

            string html = document.ToHtml(CommentsAndNotes);

            IElement code = Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("pre > code"));
            Assert.Equal("  x  y", code.TextContent);
            Assert.Equal(new[] { "line", "  x  y", "Last" }, Marks(html).Select(_ => _.TextContent).ToArray());
        }

        [Fact]
        public void WordToHtml_CommentRange_KeepsCodeParagraphsInsidePreformattedInTableCells() {
            using var document = WordDocument.Create();
            WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
            WordParagraph first = cell.AddParagraph("First line", removeExistingParagraphs: true);
            cell.AddParagraph("  x  y\n  z").StyleId("Code");
            WordParagraph last = cell.AddParagraph("Last line");
            first.GetRange(6, 4).ExtendTo(last.GetRange(0, 4)).AddComment("Spans three paragraphs", "Jane Doe", "JD");

            string html = document.ToHtml(CommentsAndNotes);

            IElement code = Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("td pre > code"));
            Assert.Equal("  x  y\n  z", code.TextContent);
            Assert.Equal(new[] { "line", "  x  y\n  z", "Last" }, Marks(html).Select(_ => _.TextContent).ToArray());
        }

        [Fact]
        public void WordToHtml_CommentRange_AcrossParagraphsRoundTrips() {
            using var document = WordDocument.Create();
            WordParagraph first = document.AddParagraph("First line");
            WordParagraph second = document.AddParagraph("Second line");
            first.GetRange(6, 4).ExtendTo(second.GetRange(0, 6)).AddComment("Spans two paragraphs", "Jane Doe", "JD");

            string html = document.ToHtml(CommentsAndNotes);

            Assert.Equal(new[] { "line", "Second" }, Marks(html).Select(_ => _.TextContent).ToArray());
            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ToWord();
            Assert.Equal("lineSecond", CommentedText(roundTrip));
        }

        [Fact]
        public void WordToHtml_Notes_LinkBackToTheirReferences() {
            using var document = WordDocument.Create();
            document.AddParagraph("Footnoted").AddFootNote("Footnote text");
            document.AddParagraph("Endnoted").AddEndNote("Endnote text");

            var page = new HtmlParser().ParseDocument(document.ToHtml(CommentsAndNotes));

            IElement footnoteLink = page.QuerySelector("#fn1 a.word-note-backref")!;
            Assert.Equal("#fnref1", footnoteLink.GetAttribute("href"));
            Assert.Equal("doc-backlink", footnoteLink.GetAttribute("role"));
            Assert.Equal("p", footnoteLink.ParentElement!.LocalName);
            Assert.NotNull(page.QuerySelector("#fnref1"));
            IElement endnoteLink = page.QuerySelector("#en1 a.word-note-backref")!;
            Assert.Equal("#enref1", endnoteLink.GetAttribute("href"));
            Assert.NotNull(page.QuerySelector("#enref1"));
        }

        [Fact]
        public void WordToHtml_NoteBackLinks_AreNotImportedAsNoteText() {
            using var document = WordDocument.Create();
            document.AddParagraph("Footnoted").AddFootNote("Footnote text");
            document.AddParagraph("Endnoted").AddEndNote("Endnote text");

            using WordDocument roundTrip = HtmlConversionDocument.Parse(document.ToHtml(CommentsAndNotes)).ToWord();

            Assert.Equal("Footnote text", Assert.Single(roundTrip.FootNotes!).Paragraphs![1].Text);
            Assert.Equal("Endnote text", Assert.Single(roundTrip.EndNotes!).Paragraphs![1].Text);
        }
    }
}
