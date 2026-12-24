using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class MarkdownOrderedListsTests {
    [Fact]
    public void SeparateOrderedListItems_InsertsBlankLineBetweenAdjacentOrderedItems() {
        const string markdown = """
            1. First check
            2. Second check
            """;

        var normalized = MarkdownInputNormalizer.Normalize(markdown, new MarkdownInputNormalizationOptions { SeparateOrderedListItems = true })
            .Replace("\r\n", "\n");

        Assert.Contains("1. First check\n\n2. Second check", normalized, StringComparison.Ordinal);
    }

    [Fact]
    public void SeparateOrderedListItems_LeavesCleanMarkdownUnchanged() {
        const string markdown = """
            1. First check

            2. Second check
            """;

        var normalized = MarkdownInputNormalizer.Normalize(markdown, new MarkdownInputNormalizationOptions { SeparateOrderedListItems = true })
            .Replace("\r\n", "\n");

        Assert.Equal(markdown.Replace("\r\n", "\n"), normalized);
    }

    [Fact]
    public void SeparateOrderedListItems_DoesNotSplitAdjacentOrderedItemsInsideFence() {
        const string markdown = """
            ```text
            1. First check
            2. Second check
            ```
            """;

        var normalized = MarkdownInputNormalizer.Normalize(markdown, new MarkdownInputNormalizationOptions { SeparateOrderedListItems = true })
            .Replace("\r\n", "\n");

        Assert.Contains("```text\n1. First check\n2. Second check\n```", normalized, StringComparison.Ordinal);
    }
}
