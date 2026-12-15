using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        private static IDocument ParseExport(WordDocument document, WordHtmlExportOptions? options = null) =>
            new HtmlParser().ParseDocument(document.ToHtml(options ?? new WordHtmlExportOptions()));

        // Word keeps _GoBack at the last edit; nothing targets it, so it is not a page anchor.
        [Fact]
        public void Test_WordToHtml_HiddenBookmarkWithoutTarget_HasNoId() {
            using var document = WordDocument.Create();
            WordBookmark.AddBookmark(document.AddParagraph("Edited here"), "_GoBack");
            WordBookmark.AddBookmark(document.AddParagraph("Named place"), "Summary");

            IDocument page = ParseExport(document);

            Assert.Null(page.GetElementById("_GoBack"));
            Assert.Equal("Named place", page.GetElementById("Summary")!.TextContent);
        }

        [Fact]
        public void Test_WordToHtml_HiddenBookmarkTargetedByLink_KeepsItsId() {
            using var document = WordDocument.Create();
            WordBookmark.AddBookmark(document.AddParagraph("Target"), "_Ref100");
            document.AddBookmarkLink("See target", "_Ref100");

            IDocument page = ParseExport(document);

            Assert.Equal("Target", page.GetElementById("_Ref100")!.TextContent);
        }

        [Fact]
        public void Test_WordToHtml_HiddenBookmarkTargetedByField_KeepsItsId() {
            using var document = WordDocument.Create();
            WordBookmark.AddBookmark(document.AddParagraph("Target"), "_Ref200");
            WordPartXml.EditBody(document, body => body.AppendChild(new W.Paragraph(
                new W.SimpleField(new W.Run(new W.Text("Target"))) { Instruction = " REF _Ref200 \\h " })));

            IDocument page = ParseExport(document);

            Assert.NotNull(page.GetElementById("_Ref200"));
        }

        // Word may split one field instruction across several instrText runs.
        [Fact]
        public void Test_WordToHtml_HiddenBookmarkTargetedBySplitFieldInstruction_KeepsItsId() {
            using var document = WordDocument.Create();
            WordBookmark.AddBookmark(document.AddParagraph("Target"), "_Ref400");
            WordPartXml.EditBody(document, body => body.AppendChild(new W.Paragraph(
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                new W.Run(new W.FieldCode(" REF _Ref") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                new W.Run(new W.FieldCode("400 \\h ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                new W.Run(new W.Text("Target")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }))));

            IDocument page = ParseExport(document);

            Assert.NotNull(page.GetElementById("_Ref400"));
        }

        // A header field can be the only reference to a body bookmark.
        [Fact]
        public void Test_WordToHtml_HiddenBookmarkTargetedByHeaderField_KeepsItsId() {
            using var document = WordDocument.Create();
            WordBookmark.AddBookmark(document.AddParagraph("Target"), "_Ref500");
            document.Sections[0].PageSetup.Header.AddParagraph("See ")
                .AddField(WordFieldType.Ref, parameters: new List<string> { "_Ref500" });

            IDocument page = ParseExport(document);

            Assert.NotNull(page.GetElementById("_Ref500"));
        }

        // A relative same-page link follows a renamed bookmark as an anchor link does.
        [Fact]
        public void Test_WordToHtml_RelativeLinkToRenamedBookmark_FollowsTheRename() {
            using var document = WordDocument.Create();
            document.AddParagraph("Noted").AddFootNote("Footnote text");
            WordBookmark.AddBookmark(document.AddParagraph("Bookmarked"), "fn1");
            document.AddHyperlink("Relative link", new Uri("#fn1", UriKind.Relative));

            IDocument page = ParseExport(document, new WordHtmlExportOptions { IncludeFootnotes = true });

            Assert.Equal("#fn1-bookmark", page.QuerySelectorAll("a").Single(_ => _.TextContent == "Relative link").GetAttribute("href"));
        }

        // A browser decodes a fragment that matches no id as written, so a percent-encoded link still reaches the bookmark.
        [Fact]
        public void Test_WordToHtml_PercentEncodedLinkToHiddenBookmark_KeepsItsId() {
            using var document = WordDocument.Create();
            WordBookmark.AddBookmark(document.AddParagraph("Target"), "_Ref100");
            document.AddHyperlink("See target", new Uri("#%5FRef100", UriKind.Relative));

            IDocument page = ParseExport(document);

            Assert.Equal("Target", page.GetElementById("_Ref100")!.TextContent);
        }

        [Fact]
        public void Test_WordToHtml_PercentEncodedLinkToRenamedBookmark_FollowsTheRename() {
            using var document = WordDocument.Create();
            document.AddParagraph("Noted").AddFootNote("Footnote text");
            WordBookmark.AddBookmark(document.AddParagraph("Bookmarked"), "fn1");
            document.AddHyperlink("Encoded link", new Uri("#%66n1", UriKind.Relative));

            IDocument page = ParseExport(document, new WordHtmlExportOptions { IncludeFootnotes = true });

            Assert.Equal("#fn1-bookmark", page.QuerySelectorAll("a").Single(_ => _.TextContent == "Encoded link").GetAttribute("href"));
        }

        // A heading whose bookmark is renamed keeps its table of contents link.
        [Fact]
        public void Test_WordToHtml_TableOfContentsLinkToRenamedHeadingBookmark_FollowsTheRename() {
            using var document = WordDocument.Create();
            document.AddTableOfContents();
            WordParagraph heading = document.AddParagraph("Introduction");
            heading.Style = WordParagraphStyles.Heading1;
            WordBookmark.AddBookmark(heading, "fn1");
            document.AddParagraph("Noted").AddFootNote("Footnote text");

            IDocument page = ParseExport(document, new WordHtmlExportOptions { IncludeFootnotes = true });

            IElement link = page.QuerySelectorAll("nav.toc a").Single(_ => _.TextContent == "Introduction");
            Assert.Equal("#fn1-bookmark", link.GetAttribute("href"));
            Assert.Equal("Introduction", page.GetElementById("fn1-bookmark")!.TextContent);
        }

        // A bookmark named like a footnote's id is renamed; the footnote and its reference keep theirs.
        [Fact]
        public void Test_WordToHtml_BookmarkNamedLikeAConverterId_IsRenamedWithItsLinks() {
            using var document = WordDocument.Create();
            document.AddParagraph("Noted").AddFootNote("Footnote text");
            WordBookmark.AddBookmark(document.AddParagraph("Bookmarked"), "fn1");
            document.AddBookmarkLink("Go to bookmark", "fn1");

            IDocument page = ParseExport(document, new WordHtmlExportOptions { IncludeFootnotes = true });

            Assert.Equal("li", page.GetElementById("fn1")!.LocalName);
            Assert.Single(page.QuerySelectorAll("[id='fn1']"));
            IElement bookmark = page.GetElementById("fn1-bookmark")!;
            Assert.Equal("Bookmarked", bookmark.TextContent);
            Assert.Equal("fn1", bookmark.GetAttribute("data-word-bookmark"));
            Assert.Equal("#fn1-bookmark", page.QuerySelectorAll("a").Single(_ => _.TextContent == "Go to bookmark").GetAttribute("href"));
            Assert.Equal("#fn1", page.GetElementById("fnref1")!.GetAttribute("href"));
        }

        // A figure and its content paragraph both carry the content's bookmark; the paragraph keeps it, as import reads it there.
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_WordToHtml_FigureContentBookmark_RoundTrips(bool captionFirst) {
            const string caption = "<figcaption>Figure 1. Results</figcaption>";
            const string content = "<p id=\"Results\"><strong>Styled</strong> content</p>";
            string source = "<figure>" + (captionFirst ? caption + content : content + caption) + "</figure>" +
                "<p><a href=\"#Results\">See results</a></p>";
            using WordDocument document = HtmlConversionDocument.Parse(source).ToWord();
            Assert.Contains(document.Bookmarks, _ => _.Name == "Results");

            string html = document.ToHtml();
            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ToWord();

            Assert.Single(new HtmlParser().ParseDocument(html).QuerySelectorAll("[id='Results']"));
            Assert.Contains(roundTrip.Bookmarks, _ => _.Name == "Results");
        }

        [Fact]
        public void Test_WordToHtml_RenamedBookmark_RoundTripsUnderItsWordName() {
            using var document = WordDocument.Create();
            document.AddParagraph("Noted").AddFootNote("Footnote text");
            WordBookmark.AddBookmark(document.AddParagraph("Bookmarked"), "fn1");
            document.AddBookmarkLink("Go to bookmark", "fn1");

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeFootnotes = true });
            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ToWord();

            Assert.Contains(roundTrip.Bookmarks, _ => _.Name == "fn1");
            Assert.DoesNotContain(roundTrip.Bookmarks, _ => _.Name == "fn1-bookmark");
            Assert.Contains(roundTrip.Hyperlinks, _ => _.Anchor == "fn1");
            Assert.Equal("Footnote text", Assert.Single(roundTrip.FootNotes!).Paragraphs![1].Text);
        }
    }
}
