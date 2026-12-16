using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void MarkdownToWord_Respects_DefaultPageSettings() {
            string md = "# Hello";
            var options = new MarkdownWordExportOptions {
                DefaultOrientation = OfficePageOrientation.Landscape,
                DefaultPageSize = WordPaperSize.A5
            };
            
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(options);
            
            Assert.Equal(OfficePageOrientation.Landscape, doc.PageSetup.Orientation);
            Assert.Equal(WordPaperSize.A5, doc.PageSetup.Size.PaperSize);
        }
    }
}