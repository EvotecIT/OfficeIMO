using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void WordToMarkdown_RendersUnderlineAndHighlight() {
            using var doc = WordDocument.Create();
            var paragraph = doc.AddParagraph();
            paragraph.AddText("underlined").UnderlineStyle = OfficeTextDecorationStyle.Single;
            paragraph.AddText(" and ");
            paragraph.AddText("highlighted").Highlight = WordHighlightColor.Yellow;

            string markdownDefault = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));
            Assert.DoesNotContain("<u>", markdownDefault);
            Assert.DoesNotContain("==highlighted==", markdownDefault);

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions {
                IncludeUnderline = true,
                IncludeHighlight = true
            }).ToMarkdown()));

            Assert.Contains("<u>underlined</u>", markdown);
            Assert.Contains("==highlighted==", markdown);
        }
    }
}

