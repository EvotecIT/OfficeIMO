using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        private static readonly WordHtmlExportOptions HeaderFooterExport = new() { IncludeHeadersAndFooters = true };

        // A first-page part left from an earlier "different first page" setting was written as well, so
        // the HTML showed two headers stacked.
        [Fact]
        public void Test_WordToHtml_FirstPageHeaderIsWrittenOnlyForADifferentFirstPage() {
            using WordDocument document = WordDocument.Create();
            WordSection section = document.Sections[0];
            section.PageSetup.Header.AddParagraph("Default header");
            section.PageSetup.FirstPageHeader.AddParagraph("First header");
            section.PageSetup.Footer.AddParagraph("Default footer");
            section.PageSetup.FirstPageFooter.AddParagraph("First footer");
            document.AddParagraph("Body");

            Assert.Equal(
                new[] { "header:default:Default header", "header:first:First header", "footer:default:Default footer", "footer:first:First footer" },
                HeaderFooterRegions(document));

            section.PageSetup.DifferentFirstPage = false;
            Assert.NotNull(section.PageSetup.GetHeader(OfficeHeaderFooterKind.First));

            Assert.Equal(
                new[] { "header:default:Default header", "footer:default:Default footer" },
                HeaderFooterRegions(document));
        }

        [Fact]
        public void Test_WordToHtml_EvenPageHeaderIsWrittenOnlyForDifferentOddAndEvenPages() {
            using WordDocument document = WordDocument.Create();
            WordSection section = document.Sections[0];
            section.PageSetup.Header.AddParagraph("Odd header");
            section.PageSetup.EvenPageHeader.AddParagraph("Even header");
            document.AddParagraph("Body");

            Assert.Equal(new[] { "header:default:Odd header", "header:even:Even header" }, HeaderFooterRegions(document));

            section.PageSetup.DifferentOddAndEvenPages = false;
            Assert.NotNull(section.PageSetup.GetHeader(OfficeHeaderFooterKind.Even));

            Assert.Equal(new[] { "header:default:Odd header" }, HeaderFooterRegions(document));
        }

        // A section whose header is linked to the previous one showed no header.
        [Fact]
        public void Test_WordToHtml_LinkedSectionShowsThePreviousSectionsHeaderAndFooter() {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].PageSetup.Header.AddParagraph("Shared header");
            document.Sections[0].PageSetup.Footer.AddParagraph("Shared footer");
            document.AddParagraph("First section");
            WordSection second = document.AddSection(WordSectionBreakType.NextPage);
            second.AddParagraph("Second section");
            Assert.Null(second.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));

            Assert.Equal(
                new[] {
                    "0:header:default:Shared header", "0:footer:default:Shared footer",
                    "1:header:default:Shared header", "1:footer:default:Shared footer"
                },
                new HtmlParser().ParseDocument(document.ToHtml(HeaderFooterExport))
                    .QuerySelectorAll("header, footer")
                    .Select(_ => _.GetAttribute("data-section-index") + ":" + Describe(_))
                    .ToArray());
        }

        private static string[] HeaderFooterRegions(WordDocument document) =>
            new HtmlParser().ParseDocument(document.ToHtml(HeaderFooterExport))
                .QuerySelectorAll("header, footer")
                .Select(Describe)
                .ToArray();

        private static string Describe(IElement region) =>
            region.LocalName + ":" + region.GetAttribute("data-type") + ":" + region.TextContent;
    }
}
