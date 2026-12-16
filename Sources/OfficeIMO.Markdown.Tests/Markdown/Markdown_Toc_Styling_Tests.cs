using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite {
    public class Markdown_Toc_Styling_Tests {
        [Fact]
        public void Toc_ScrollSpy_Adds_Nav_And_Script() {
            var md = MarkdownDocument.Create();
            md.AddHeading("Doc", 1);
            md.AddHeading("Install", 2);
            md.AddParagraph("...");
            md.AddHeading("Usage", 2);
            md.AddParagraph("...");
            md.AddTableOfContents(new MarkdownTocOptions {
                MinLevel = 2,
                MaxLevel = 2,
                Layout = MarkdownTocLayout.Panel,
                ScrollSpy = true,
                IncludeTitle = true,
                Title = "Contents"
            });

            var html = md.ToHtml(new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Doc" }, Style = OfficeHtmlStyle.Clean });

            Assert.Contains("<nav role=\"navigation\"", html);
            Assert.Contains("class=\"md-toc", html);
            Assert.Contains("data-md-scrollspy=\"1\"", html);
            // Our ScrollSpy script uses IntersectionObserver
            Assert.Contains("IntersectionObserver", html);
        }

        [Fact]
        public void Toc_SidebarRight_Renders_Classes() {
            var md = MarkdownDocument.Create();
            md.AddHeading("Doc", 1);
            md.AddHeading("One", 2);
            md.AddHeading("Two", 2);
            md.AddTableOfContents(new MarkdownTocOptions {
                MinLevel = 2,
                Layout = MarkdownTocLayout.SidebarRight,
                Sticky = true,
                IncludeTitle = true,
                Title = "On this page"
            });
            var html = md.ToHtml(new MarkdownHtmlExportOptions { Style = OfficeHtmlStyle.GitHubLike });
            Assert.Contains("md-toc sidebar right sticky", html);
            Assert.Contains("On this page", html);
        }

        [Fact]
        public void Toc_SidebarRight_Keeps_Footnotes_In_Content_Column() {
            var markdown = """
# Doc

See note[^1].

## One

[TOC layout=sidebar-right min=2 max=2 title="On this page"]

[^1]: Footnote text
""";

            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);
            var html = doc.ToHtml(new MarkdownHtmlExportOptions { Style = OfficeHtmlStyle.Clean });

            Assert.Contains("class=\"md-layout two-col right\"", html);
            Assert.Contains("class=\"md-content\"", html);
            Assert.Contains("class=\"footnotes\"", html);
            Assert.Contains("Footnote text", html);
        }
    }
}

