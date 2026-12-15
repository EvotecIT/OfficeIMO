using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        // A numbered heading was written as a list item, losing its heading tag and its id.
        [Fact]
        public void Test_WordToHtml_NumberedHeadingsStayHeadingsWithTheirNumbers() {
            using WordDocument document = WordDocument.Create();
            AddNumberedHeadings(document);

            IDocument html = new HtmlParser().ParseDocument(document.ToHtml());

            Assert.Empty(html.QuerySelectorAll("ol, ul, li"));
            Assert.Equal(
                new[] { "H1:1 Introduction", "H2:1.1 Scope", "H1:2 Design" },
                html.QuerySelectorAll("h1, h2").Select(_ => _.TagName + ":" + _.TextContent).ToArray());
            Assert.Equal(
                new[] { "1 ", "1.1 ", "2 " },
                html.QuerySelectorAll("h1 > span.heading-number:first-child, h2 > span.heading-number:first-child")
                    .Select(_ => _.TextContent)
                    .ToArray());
            Assert.Equal("Body text.", html.QuerySelector("p")!.TextContent);
        }

        [Fact]
        public void Test_WordToHtml_TableOfContentsLinksReachNumberedHeadings() {
            using WordDocument document = WordDocument.Create();
            document.AddTableOfContents();
            AddNumberedHeadings(document);

            IDocument html = new HtmlParser().ParseDocument(document.ToHtml());

            IElement[] links = html.QuerySelectorAll("nav.toc a").ToArray();
            Assert.Equal(new[] { "Introduction", "Scope", "Design" }, links.Select(_ => _.TextContent).ToArray());
            Assert.All(links, link => {
                string href = Assert.IsType<string>(link.GetAttribute("href"));
                IElement target = Assert.IsAssignableFrom<IElement>(html.GetElementById(href.Substring(1)));
                Assert.Matches("^H[12]$", target.TagName);
                Assert.EndsWith(link.TextContent, target.TextContent, StringComparison.Ordinal);
            });
        }

        [Fact]
        public void Test_WordToHtml_NumberedHeadingsRoundTripWithoutRepeatingTheirNumbers() {
            using WordDocument document = WordDocument.Create();
            AddNumberedHeadings(document);
            string html = document.ToHtml();

            using WordDocument roundTrip = HtmlConversionDocument.Parse(html)
                .ToWord(new HtmlWordExportOptions { SupportsHeadingNumbering = true });

            WordParagraph[] headings = roundTrip.Paragraphs.Where(_ => _.IsListItem && _.Text.Length > 0).ToArray();
            Assert.Equal(new[] { "Introduction", "Scope", "Design" }, headings.Select(_ => _.Text).ToArray());
            Assert.Equal(new int?[] { 0, 1, 0 }, headings.Select(_ => _.ListItemLevel).ToArray());
        }

        private static void AddNumberedHeadings(WordDocument document) {
            WordList headings = document.AddList(WordListStyle.Headings111);
            headings.AddItem("Introduction", 0).Style = WordParagraphStyles.Heading1;
            headings.AddItem("Scope", 1).Style = WordParagraphStyles.Heading2;
            document.AddParagraph("Body text.");
            headings.AddItem("Design", 0).Style = WordParagraphStyles.Heading1;
        }
    }
}
