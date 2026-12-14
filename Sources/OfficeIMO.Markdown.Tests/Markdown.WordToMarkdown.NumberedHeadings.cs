using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        // A numbered heading ("1 Introduction") used to be written as "# 1. Introduction": a heading and a list item at once.
        [Fact]
        public void WordToMarkdown_NumberedHeadingsStayHeadingsWithTheirNumbers() {
            using WordDocument document = WordDocument.Create();
            AddNumberedMarkdownHeadings(document.AddList(WordListStyle.Headings111));
            document.AddParagraph("Body text.");

            string[] lines = MarkdownLines(document.ToMarkdown().ToMarkdown());

            Assert.Equal(new[] { "# 1 Introduction", "## 1.1 Scope", "# 2 Design", "Body text." }, lines);
        }

        [Fact]
        public void WordToMarkdown_NumberedHeadingsInTableCellsKeepTheirNumbersOutOfLists() {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(1, 2);
            AddNumberedMarkdownHeadings(table.Rows[0].Cells[0].AddList(WordListStyle.Headings111));
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Other";

            string markdown = document.ToMarkdown().ToMarkdown();

            Assert.Contains("1 Introduction", markdown, StringComparison.Ordinal);
            Assert.Contains("1.1 Scope", markdown, StringComparison.Ordinal);
            Assert.Contains("2 Design", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("1. Introduction", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("- Introduction", markdown, StringComparison.Ordinal);
        }

        [Fact]
        public void WordToMarkdown_NumberedHeadingsInHeadersStayHeadings() {
            using WordDocument document = WordDocument.Create();
            AddNumberedMarkdownHeadings(document.PageSetup.Header.AddList(WordListStyle.Headings111));
            document.AddParagraph("Body text.");

            string markdown = document.ToMarkdown(new WordMarkdownExportOptions { IncludeHeadersAndFootersAsSemanticBlocks = true }).ToMarkdown();

            string[] lines = MarkdownLines(markdown);
            Assert.Contains("# 1 Introduction", lines);
            Assert.Contains("## 1.1 Scope", lines);
            Assert.Contains("# 2 Design", lines);
        }

        [Fact]
        public void WordToMarkdown_ChunksNumberTheirHeadingsLikeTheDocument() {
            using WordDocument document = WordDocument.Create();
            AddNumberedMarkdownHeadings(document.AddList(WordListStyle.Headings111));

            string[] chunks = document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown).ToArray();

            Assert.Contains(chunks, chunk => chunk.Contains("# 1 Introduction", StringComparison.Ordinal));
            Assert.Contains(chunks, chunk => chunk.Contains("## 1.1 Scope", StringComparison.Ordinal));
            Assert.Contains(chunks, chunk => chunk.Contains("# 2 Design", StringComparison.Ordinal));
            Assert.DoesNotContain(chunks, chunk => chunk.Contains("1. ", StringComparison.Ordinal));
        }

        private static void AddNumberedMarkdownHeadings(WordList headings) {
            headings.AddItem("Introduction", 0).Style = WordParagraphStyles.Heading1;
            headings.AddItem("Scope", 1).Style = WordParagraphStyles.Heading2;
            headings.AddItem("Design", 0).Style = WordParagraphStyles.Heading1;
        }

        private static string[] MarkdownLines(string markdown) =>
            markdown.Replace("\r\n", "\n").Split('\n').Where(line => line.Trim().Length > 0).ToArray();
    }
}
