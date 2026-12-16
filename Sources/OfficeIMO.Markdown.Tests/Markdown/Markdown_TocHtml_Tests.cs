using System.Text.RegularExpressions;
using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite {
    public class Markdown_TocHtml_Tests {
        [Fact]
        public void Toc_Html_NestedLists_AreInsideParentLi() {
            var md = MarkdownDocument.Create();
            md.AddHeading("H2", 2);
            md.AddTableOfContents(new MarkdownTocOptions { IncludeTitle = false, MinLevel = 2, MaxLevel = 6 });
            md.AddHeading("H3", 3);

            var html = md.ToHtml(new MarkdownHtmlExportOptions { Style = OfficeHtmlStyle.Clean });
            var normalized = Regex.Replace(html, "\\s+", "");

            // Correct structure: nested <ul> appears before closing the parent <li>
            Assert.Contains("<li><ahref=\"#h2\">H2</a><ul>", normalized);

            // Broken structure must not occur: closing </li> immediately followed by nested <ul>
            Assert.DoesNotContain("</li><ul>", normalized);
        }

        [Fact]
        public void Toc_Html_Clamps_OutOfRange_Level_Settings() {
            var md = MarkdownDocument.Create();
            md.AddTableOfContents(new MarkdownTocOptions { IncludeTitle = true, Title = "Contents", MinLevel = 0, MaxLevel = 99, TitleLevel = 9 });
            md.AddHeading("Intro", 1);
            md.AddHeading("Deep", 6);

            var html = md.ToHtml(new MarkdownHtmlExportOptions { Style = OfficeHtmlStyle.Clean });

            Assert.Contains("<h6>Contents</h6>", html);
            Assert.DoesNotContain("<h9", html);
            Assert.Contains("href=\"#intro\">Intro</a>", html);
            Assert.Contains("href=\"#deep\">Deep</a>", html);
        }

        [Fact]
        public void Toc_Html_Normalizes_OutOfRange_MinAndMaxLevels() {
            var md = MarkdownDocument.Create();
            md.AddTableOfContents(new MarkdownTocOptions { IncludeTitle = false, MinLevel = 8, MaxLevel = 9, RequireTopLevel = false });
            md.AddHeading("Deep", 6);

            var html = md.ToHtml(new MarkdownHtmlExportOptions { Style = OfficeHtmlStyle.Clean });

            Assert.Contains("href=\"#deep\">Deep</a>", html);
        }

        [Fact]
        public void Toc_Html_PreviousHeading_Scope_Matches_Markdown_Rendering() {
            var md = MarkdownDocument.Create();
            md.AddHeading("Doc", 1);
            md.AddHeading("Intro", 2);
            md.AddHeading("Intro Child", 3);
            md.AddHeading("Appendix", 2);
            md.AddHeading("Extra", 3);
            md.AddTableOfContents(new MarkdownTocOptions {
                Title = "Appendix Contents",
                MinLevel = 3,
                TitleLevel = 3,
                Scope = MarkdownTocScope.PreviousHeading
            });

            var html = md.ToHtml(new MarkdownHtmlExportOptions
            {
                Style = OfficeHtmlStyle.Clean,
                IncludeAnchorLinks = false,
                ShowAnchorIcons = false
            });

            Assert.Contains("href=\"#extra\">Extra</a>", html);
            Assert.DoesNotContain("href=\"#intro-child\">Intro Child</a>", html);
        }
    }
}

