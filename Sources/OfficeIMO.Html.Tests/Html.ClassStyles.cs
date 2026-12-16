using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Html {
        [Fact]
        public void HtmlToWord_ClassStyles_Paragraph() {
            string html = "<p class=\"title\">Text</p>";
            var options = new HtmlWordExportOptions();
            options.ClassStyles["title"] = WordParagraphStyle.Heading1;
            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options);
            Assert.Equal(WordParagraphStyle.Heading1, doc.Paragraphs[0].Style);
        }

        [Fact]
        public void HtmlToWord_ClassStyles_ListItem() {
            string html = "<ul><li class=\"special\">Item</li></ul>";
            var options = new HtmlWordExportOptions();
            options.ClassStyles["special"] = WordParagraphStyle.Heading2;
            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options);
            Assert.Equal(WordParagraphStyle.Heading2, doc.Paragraphs[0].Style);
        }
    }
}
