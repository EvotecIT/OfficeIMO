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

    [Theory]
    [InlineData("alpha\r\nbeta", "alpha\r\nbeta")]
    [InlineData("1. a\r\n2. b\r\n", "1. a\r\n\r\n2. b\r\n")]
    [InlineData("- a\n    1. b\n    2. c", "- a\n    1. b\n\n    2. c")]
    [InlineData("+ + +\n    1. a\n    2. b", "+ + +\n    1. a\n\n    2. b")]
    [InlineData("- a\n\n ---\n\n    1. x\n    2. y", "- a\n\n ---\n\n    1. x\n    2. y")]
    [InlineData("- a\n\n~~~\ncode\n~~~\n\n    1. x\n    2. y", "- a\n\n~~~\ncode\n~~~\n\n    1. x\n    2. y")]
    public void SeparateOrderedListItems_KeepsIndentationAndLineEndings(string markdown, string expected) =>
        Assert.Equal(expected, MarkdownInputNormalizer.Normalize(markdown, new MarkdownInputNormalizationOptions { SeparateOrderedListItems = true }));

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
