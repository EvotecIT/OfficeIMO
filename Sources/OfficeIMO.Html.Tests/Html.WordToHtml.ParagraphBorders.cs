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
    }
}
