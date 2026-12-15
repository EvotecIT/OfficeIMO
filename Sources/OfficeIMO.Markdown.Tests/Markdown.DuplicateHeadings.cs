using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void Markdown_DuplicateHeadingsProduceUniqueAnchors() {
            var doc = MarkdownDocument.Create();
            doc.AddTableOfContents(new MarkdownTocOptions { IncludeTitle = false, MinLevel = 2, PlaceAtTop = true });
            doc.AddHeading("Intro", 1);
            doc.AddHeading("Repeat me", 2);
            doc.AddHeading("Repeat me", 2);
            doc.AddHeading("Repeat me", 2);

            string markdown = doc.ToMarkdown();
            Assert.Contains("- [Repeat me](#repeat-me)", markdown);
            Assert.Contains("- [Repeat me](#repeat-me-1)", markdown);
            Assert.Contains("- [Repeat me](#repeat-me-2)", markdown);

            string html = doc.ToHtml();
            Assert.Contains("<h2 id=\"repeat-me\"", html);
            Assert.Contains("<h2 id=\"repeat-me-1\"", html);
            Assert.Contains("<h2 id=\"repeat-me-2\"", html);
            Assert.Contains("href=\"#repeat-me\"", html);
            Assert.Contains("href=\"#repeat-me-1\"", html);
            Assert.Contains("href=\"#repeat-me-2\"", html);
        }
    }
}
