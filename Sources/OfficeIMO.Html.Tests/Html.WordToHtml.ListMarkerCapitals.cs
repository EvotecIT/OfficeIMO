using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Theory]
        [InlineData(null, false, "lower-roman lower-roman")]
        [InlineData(true, false, "upper-roman upper-roman")]
        [InlineData(null, true, "lower-roman upper-roman")]
        [InlineData(false, true, "lower-roman lower-roman")]
        public void WordToHtml_ListLabelsTakeCapitalsFromTheLevelAndTheParagraphMark(bool? level, bool secondMark, string expected) {
            using WordDocument source = WordDocument.Create();
            WordList list = source.AddList(WordListStyle.Numbered);
            list.AddItem("first");
            list.AddItem("second");
            using WordDocument document = EditListLabels(source, W.NumberFormatValues.LowerRoman, level, secondMark ? "second" : null);

            IDocument html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeListStyles = true }));

            string listStyle = html.QuerySelector("ol")!.GetAttribute("style")!;
            Assert.Equal(expected, string.Join(" ", html.QuerySelectorAll("li").Select(item => (item.GetAttribute("style") ?? listStyle).Split(':').Last())));
            Assert.Equal("firstsecond", string.Concat(html.QuerySelectorAll("li").Select(item => item.TextContent)));
        }

        [Fact]
        public void WordToHtml_ListLabelsKeepTheirCapitalsWithoutListStyles() {
            using WordDocument source = WordDocument.Create();
            WordList list = source.AddList(WordListStyle.Numbered);
            list.AddItem("first");
            list.AddItem("second");
            using WordDocument document = EditListLabels(source, W.NumberFormatValues.LowerRoman, null, "first");

            IDocument html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeListStyles = false, IncludeListDefinitions = false }));

            string listType = html.QuerySelector("ol")!.GetAttribute("type")!;
            Assert.Equal("I i", string.Join(" ", html.QuerySelectorAll("li").Select(item => item.GetAttribute("type") ?? listType)));
        }

        [Fact]
        public void WordToHtml_HeadingNumbersTakeCapitalsFromTheParagraphMark() {
            using WordDocument source = WordDocument.Create();
            WordList list = source.AddList(WordListStyle.Headings111);
            list.AddItem("plain").Style = WordParagraphStyle.Heading1;
            list.AddItem("marked").Style = WordParagraphStyle.Heading1;
            using WordDocument document = EditListLabels(source, W.NumberFormatValues.LowerRoman, null, "marked");

            IDocument html = new HtmlParser().ParseDocument(document.ToHtml());

            Assert.Equal(new[] { "i plain", "II marked" }, html.QuerySelectorAll("h1").Select(heading => heading.TextContent));

            // A label of plain text has capitals as well.
            using WordDocument literal = WordPackageFixture.Edit(document, package => {
                foreach (W.Level level in package.MainDocumentPart!.NumberingDefinitionsPart!.Numbering!.Descendants<W.Level>()) {
                    level.NumberingFormat = new W.NumberingFormat { Val = W.NumberFormatValues.None };
                    level.LevelText = new W.LevelText { Val = "Part" };
                }
            });
            html = new HtmlParser().ParseDocument(literal.ToHtml());
            Assert.Equal(new[] { "Part plain", "PART marked" }, html.QuerySelectorAll("h1").Select(heading => heading.TextContent));
        }

        private static WordDocument EditListLabels(WordDocument source, W.NumberFormatValues format, bool? levelCaps, string? markedText) =>
            WordPackageFixture.Edit(source, package => {
                foreach (W.Level level in package.MainDocumentPart!.NumberingDefinitionsPart!.Numbering!.Descendants<W.Level>()) {
                    level.NumberingFormat = new W.NumberingFormat { Val = format };
                    level.NumberingSymbolRunProperties = levelCaps is { } caps ? new W.NumberingSymbolRunProperties(new W.Caps { Val = caps }) : null;
                }
                foreach (W.Paragraph paragraph in WordPackageFixture.Body(package).Elements<W.Paragraph>().Where(item => item.InnerText == markedText))
                    paragraph.ParagraphProperties!.ParagraphMarkRunProperties = new W.ParagraphMarkRunProperties(new W.Caps());
            });
    }
}
