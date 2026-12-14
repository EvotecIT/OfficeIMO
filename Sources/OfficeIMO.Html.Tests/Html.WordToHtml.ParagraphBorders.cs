using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_HorizontalRuleKeepsBottomBorder() {
            using var document = WordDocument.Create();
            document.AddParagraph().AddHorizontalLine(WordBorderStyle.Dashed, OfficeColor.Parse("C00000"), 12);

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeDefaultCss = false });

            var rule = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelector("hr")!;
            Assert.Equal("border:0;border-top:1.5pt dashed #c00000", rule.GetAttribute("style"), ignoreCase: true);

            using var roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var paragraph = Assert.Single(roundTrip.Paragraphs, _ => _.Borders.BottomStyle != null);
            Assert.Equal(WordBorderStyle.Dashed, paragraph.Borders.BottomStyle);
            Assert.Equal(OfficeLength.Points(1.5), paragraph.Borders.BottomSize);
            Assert.Equal(OfficeColor.Parse("C00000"), paragraph.Borders.BottomColor);
        }

        private static WordParagraph AddSpacedBoxParagraph(WordDocument document, string text) {
            var paragraph = document.AddParagraph(text);
            paragraph.IndentationBefore = OfficeLength.Points(36);
            paragraph.Borders.LeftStyle = paragraph.Borders.RightStyle = paragraph.Borders.TopStyle = paragraph.Borders.BottomStyle = WordBorderStyle.Single;
            paragraph.Borders.LeftSize = paragraph.Borders.RightSize = paragraph.Borders.TopSize = paragraph.Borders.BottomSize = OfficeLength.Points(1);
            paragraph.Borders.LeftSpace = paragraph.Borders.RightSpace = OfficeLength.Points(4);
            paragraph.Borders.TopSpace = paragraph.Borders.BottomSpace = OfficeLength.Points(2);
            return paragraph;
        }

        // w:space is the gap between a border and the text. Word keeps the text at its indent and
        // draws a side border outside it, so the margin gives up the space and the border width.
        [Fact]
        public void Test_WordToHtml_ParagraphBorders_SpaceIsPaddingOutsideTheIndent() {
            using var document = WordDocument.Create();
            AddSpacedBoxParagraph(document, "Boxed");

            var html = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(document.ToHtml());

            string style = html.QuerySelectorAll("p").Single(_ => _.TextContent == "Boxed").GetAttribute("style")!;
            Assert.Contains("padding-left:4pt", style);
            Assert.Contains("padding-right:4pt", style);
            Assert.Contains("padding-top:2pt", style);
            Assert.Contains("padding-bottom:2pt", style);
            Assert.Contains("margin-left:31pt", style);
            Assert.Contains("margin-right:-5pt", style);
        }

        [Fact]
        public void Test_WordToHtml_ParagraphBorders_SpaceAndIndentRoundTrip() {
            using var document = WordDocument.Create();
            AddSpacedBoxParagraph(document, "Boxed");

            string html = document.ToHtml(new WordHtmlExportOptions { IncludeDefaultCss = false });
            using var roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = Assert.Single(roundTrip.Paragraphs, _ => _.Text == "Boxed");
            Assert.Equal(OfficeLength.Points(36), paragraph.IndentationBefore);
            Assert.Null(paragraph.IndentationAfter);
            Assert.Equal(OfficeLength.Points(4), paragraph.Borders.LeftSpace);
            Assert.Equal(OfficeLength.Points(4), paragraph.Borders.RightSpace);
            Assert.Equal(OfficeLength.Points(2), paragraph.Borders.TopSpace);
            Assert.Equal(OfficeLength.Points(2), paragraph.Borders.BottomSpace);
            Assert.Null(paragraph.LineSpacingBefore);
        }
    }
}
