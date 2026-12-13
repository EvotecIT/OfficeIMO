using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void WordToMarkdown_UsesSpecifiedFontForCode() {
            using var doc = WordDocument.Create();
            string codeFont = WordFontResolver.Resolve("sans-serif")!;
            string normalFont = WordFontResolver.Resolve("serif")!;

            var paragraph = doc.AddParagraph();
            paragraph.AddText("code").FontFamily(codeFont);
            paragraph.AddText(" normal").FontFamily(normalFont);

            var options = new WordMarkdownExportOptions {
                CodeFontFamily = codeFont
            };

            string markdown = doc.ToMarkdown(options).ToMarkdown();

            Assert.Contains("`code`", markdown);
            Assert.Contains("normal", markdown);
            Assert.DoesNotContain("`normal`", markdown);
        }
    }
}