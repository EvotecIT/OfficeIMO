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

        // A page break or an equation splits a paragraph into several blocks; only the first has the label.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void WordToMarkdown_ParagraphSplitIntoBlocksWritesItsNumberOnce(bool equation) {
            using WordDocument document = WordDocument.Create();
            WordParagraph heading = document.AddList(WordListStyle.Headings111).AddItem("Introduction", 0);
            heading.Style = WordParagraphStyle.Heading1;
            if (equation) heading.AddEquation("<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>");
            else heading.AddBreak(WordBreakType.Page);
            heading.AddText("Continued");

            string[] headings = MarkdownLines(document.ToMarkdown(new WordMarkdownExportOptions { PageBreakMode = WordMarkdownPageBreakMode.SemanticBlock }).ToMarkdown())
                .Where(line => line.StartsWith("#", StringComparison.Ordinal)).ToArray();

            Assert.Equal(new[] { "# 1 Introduction", "# Continued" }, headings);
        }

        // Word draws the label of a paragraph that has no text of its own, and draws it before anything else in the paragraph.
        [Theory]
        [InlineData("empty", "Note")]
        [InlineData("heading", "# Note")]
        [InlineData("page break", "Note")]
        [InlineData("border", "Note")]
        [InlineData("equation", "Note|```math|x|```")]
        public void WordToMarkdown_ParagraphWithoutTextKeepsItsLabel(string content, string expected) {
            using WordDocument document = WordDocument.Create();
            WordList list = document.AddList(WordListStyle.Headings111);
            list.Numbering.Levels[0].NumberFormat = WordNumberFormat.None;
            list.Numbering.Levels[0].LevelText = "Note";
            WordParagraph item = list.AddItem("", 0);
            item.Style = content == "heading" ? WordParagraphStyle.Heading1 : WordParagraphStyle.Normal;
            if (content == "page break") item.AddBreak(WordBreakType.Page);
            if (content == "border") item.Borders.BottomStyle = WordBorderStyle.Single;
            if (content == "equation") item.AddEquation("<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>");
            document.AddParagraph("Body");

            var options = new WordMarkdownExportOptions { PageBreakMode = WordMarkdownPageBreakMode.HorizontalRule };
            // Chunks leave the rule of the page break out.
            string[] whole = MarkdownLines(document.ToMarkdown(options).ToMarkdown()).Select(line => line.Trim()).Where(line => line != "---").ToArray();
            string[] chunks = document.ExtractMarkdownChunks(options).SelectMany(chunk => MarkdownLines(chunk.Markdown)).Select(line => line.Trim()).ToArray();

            Assert.Equal(expected.Split('|').Append("Body"), whole);
            Assert.Equal(whole, chunks);
        }

        // The text of a label is literal in the document and in its chunks.
        [Theory]
        [InlineData("*Rule*", @"\*Rule\*")]
        [InlineData("<b>&copy;", "&lt;b&gt;&amp;copy;")]
        public void WordToMarkdown_LabelTextIsLiteral(string label, string written) {
            using WordDocument document = WordDocument.Create();
            WordList list = document.AddList(WordListStyle.Headings111);
            list.Numbering.Levels[0].NumberFormat = WordNumberFormat.None;
            list.Numbering.Levels[0].LevelText = label;
            list.AddItem("Scope", 0).Style = WordParagraphStyle.Heading1;
            list.AddItem("Body", 0).Style = WordParagraphStyle.Normal;

            string[] whole = MarkdownLines(document.ToMarkdown().ToMarkdown());
            string[] chunks = document.ExtractMarkdownChunks().SelectMany(chunk => MarkdownLines(chunk.Markdown)).ToArray();

            Assert.Equal(new[] { "# " + written + " Scope", written + " Body" }, whole);
            Assert.Equal(whole, chunks);
        }

        // Without a separator, a label and the text behind it can look like a Markdown marker.
        [Theory]
        [InlineData("1", ". Item", @"1\. Item")]
        [InlineData("1", "2) Item", @"12\) Item")]
        [InlineData("-", " Item", @"\- Item")]
        [InlineData("1.", " Item", @"1\. Item")]
        [InlineData("Note", ". Item", "Note. Item")]
        [InlineData("Note:", " Item", "Note: Item")]
        [InlineData("1.", " Term: Item", @"1\. Term: Item")]
        public void WordToMarkdown_LabelAndTextDoNotFormAListMarker(string label, string text, string expected) {
            using WordDocument document = WordDocument.Create();
            WordList list = document.AddList(WordListStyle.Headings111);
            list.Numbering.Levels[0].NumberFormat = WordNumberFormat.None;
            list.Numbering.Levels[0].LevelText = label;
            list.Numbering.Levels[0].LevelSuffix = WordListLevelSuffix.Nothing;
            list.AddItem(text, 0).Style = WordParagraphStyle.Normal;

            string[] whole = MarkdownLines(document.ToMarkdown().ToMarkdown());
            string[] chunks = document.ExtractMarkdownChunks().SelectMany(chunk => MarkdownLines(chunk.Markdown)).ToArray();

            Assert.Equal(new[] { expected }, whole);
            Assert.Equal(whole, chunks);
        }

        // Levels 0 and 2 show no number, so their paragraphs belong to the visible item above them.
        [Fact]
        public void WordToMarkdown_ParagraphsWithoutAMarkerStayUnderTheirVisibleParent() {
            using WordDocument document = WordDocument.Create();
            WordList list = document.AddList(WordListStyle.Numbered);
            list.Numbering.Levels[0].LevelText = "%2";
            list.Numbering.Levels[2].LevelText = "%4";
            foreach ((string text, int level) in new[] { ("Root", 0), ("A", 1), ("Group", 2), ("B", 3), ("Other", 2) }) list.AddItem(text, level);

            string[] lines = MarkdownLines(document.ToMarkdown().ToMarkdown());

            Assert.Equal(new[] { "Root", "1. A", "   Group", "     1. B", "   Other" }, lines);
        }

        private static void AddNumberedMarkdownHeadings(WordList headings) {
            headings.AddItem("Introduction", 0).Style = WordParagraphStyle.Heading1;
            headings.AddItem("Scope", 1).Style = WordParagraphStyle.Heading2;
            headings.AddItem("Design", 0).Style = WordParagraphStyle.Heading1;
        }

        private static string[] MarkdownLines(string markdown) =>
            markdown.Replace("\r\n", "\n").Split('\n').Where(line => line.Trim().Length > 0).ToArray();
    }
}
