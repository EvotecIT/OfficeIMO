using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite {
    public class Markdown_TableBlock_Editing_Tests {
        [Fact]
        public void TableIsEditedThroughItsMethodsAndRendersTheEditedRows() {
            var table = new TableBlock()
                .AddColumn("Name")
                .AddColumn("Amount", OfficeAlignment.Right)
                .AddRow("Alpha", "1")
                .AddRow("Beta", "2")
                .AddRow(new[] { "Gamma", null! });

            table.RemoveRow(1);

            Assert.Equal(new[] { "Name", "Amount" }, table.Headers);
            Assert.Equal(new OfficeAlignment?[] { null, OfficeAlignment.Right }, table.Alignments);
            Assert.Equal(new[] { "Gamma", string.Empty }, table.Rows[1]);
            Assert.Equal(2, table.BodyRows.Count);
            string markdown = ((IMarkdownBlock)table).RenderMarkdown();
            Assert.Contains("| Alpha | 1 |", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("Beta", markdown, StringComparison.Ordinal);
            Assert.Contains("---:", markdown, StringComparison.Ordinal);
            Assert.Throws<ArgumentOutOfRangeException>(() => table.RemoveRow(2));
        }
    }
}
