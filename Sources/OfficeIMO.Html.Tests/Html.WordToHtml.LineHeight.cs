using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Theory]
        [InlineData("Calibri", 1D, "1.2207")]
        [InlineData("Arial", 1D, "1.1499")]
        [InlineData("Arial", 2D, "2.2998")]
        [InlineData("Unlisted Face", 1.5D, "1.725")]
        public void WordToHtml_LineSpacingMultiple_IsAMultipleOfTheFontsSingleLine(string font, double multiple, string expected) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Lines");
            paragraph.FontFamily = font;
            paragraph.LineSpacing = OfficeLineSpacing.Multiple(multiple);

            string html = document.ToHtml(new WordHtmlExportOptions());

            string style = new HtmlParser().ParseDocument(html).QuerySelector("p")!.GetAttribute("style")!;
            Assert.Contains("line-height:" + expected, style, StringComparison.Ordinal);
        }

        // Word sizes the line from its tallest font, whichever run comes first.
        [Theory]
        [InlineData("Arial", "Comic Sans MS")]
        [InlineData("Comic Sans MS", "Arial")]
        public void WordToHtml_LineSpacingMultiple_FollowsTheParagraphsTallestFont(string firstFont, string secondFont) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("First ");
            paragraph.FontFamily = firstFont;
            paragraph.AddText("second").FontFamily = secondFont;
            paragraph.LineSpacing = OfficeLineSpacing.Multiple(1.5);

            string html = document.ToHtml(new WordHtmlExportOptions());

            string style = new HtmlParser().ParseDocument(html).QuerySelector("p")!.GetAttribute("style")!;
            Assert.Contains("line-height:2.0904", style, StringComparison.Ordinal);
        }

        [Theory]
        [InlineData("Arial", "1.1499", 240)]
        [InlineData("Calibri", "1.5", 295)]
        [InlineData("Unlisted Face", "2.3", 480)]
        public void HtmlToWord_UnitlessLineHeight_IsDividedByTheFontsSingleLine(string font, string lineHeight, int expectedLine) {
            string html = $"<p style=\"font-family:'{font}';line-height:{lineHeight}\">Lines</p>";

            using WordDocument document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            WordParagraph paragraph = document.Paragraphs[0];
            Assert.Equal(WordLineSpacingRule.Auto, paragraph.NativeLineSpacingRule);
            Assert.Equal(expectedLine, paragraph.NativeLineSpacingValue);
        }

        // The blockquote and its paragraph both set the line height of one Word paragraph; it is divided once.
        [Fact]
        public void HtmlToWord_NestedLineHeight_IsDividedOnce() {
            const string html = "<blockquote style=\"line-height:1.5\"><p style=\"font-family:Calibri;line-height:1.5\">Quoted</p></blockquote>";

            using WordDocument document = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            WordParagraph paragraph = Assert.Single(document.Paragraphs, _ => _.Text == "Quoted");
            Assert.Equal(295, paragraph.NativeLineSpacingValue);
        }

        [Theory]
        [InlineData("Calibri", 1D)]
        [InlineData("Arial", 1.5D)]
        [InlineData("Times New Roman", 2D)]
        public void WordHtmlRoundTrip_KeepsTheLineSpacingMultiple(string font, double multiple) {
            using WordDocument source = WordDocument.Create();
            WordParagraph paragraph = source.AddParagraph("Lines");
            paragraph.FontFamily = font;
            paragraph.LineSpacing = OfficeLineSpacing.Multiple(multiple);

            string html = source.ToHtml(new WordHtmlExportOptions());
            using WordDocument roundTrip = HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            Assert.Equal(multiple, roundTrip.Paragraphs[0].LineSpacing?.MultipleValue);
        }
    }
}
