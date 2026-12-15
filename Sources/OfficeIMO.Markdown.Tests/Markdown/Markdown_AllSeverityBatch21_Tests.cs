using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public class MarkdownAllSeverityBatch21Tests {
    [Theory]
    [InlineData(@"\\")]
    [InlineData(@"\#")]
    [InlineData(@"\+")]
    [InlineData(@"\-")]
    [InlineData(@"\.")]
    [InlineData(@"\!")]
    [InlineData(@"\(")]
    [InlineData(@"\}")]
    [InlineData(@"\~")]
    public void RawTableCellsPreserveLiteralBackslashes(string value) {
        TableBlock table = new();
        table.HeaderList.Add("Value");
        table.RowList.Add(new[] { value });

        using var document = MarkdownDocument.Create();
        document.Add(table);
        string markdown = document.ToMarkdown();
        MarkdownDocument reparsed = MarkdownDocument.Parse(markdown);
        TableBlock reparsedTable = Assert.IsType<TableBlock>(Assert.Single(reparsed.Blocks));

        Assert.Equal(value, reparsedTable.Rows[0][0]);
    }
}
