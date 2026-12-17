using OfficeIMO.Markdown;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class RenderingPolicyContractTests {
    [Fact]
    public void NativeAndImportedCaptionsRejectUnknownPositionsBeforeInsertion() {
        var imported = new HtmlWordExportOptions { TableCaptionPosition = (WordCaptionPosition)42 };
        Assert.Throws<ArgumentOutOfRangeException>(() => imported.Validate());

        using var document = WordDocument.Create();
        var table = document.AddTable(1, 1);
        var figure = document.AddParagraph("Figure");
        var before = document.Paragraphs.Select(p => p.Text).ToArray();
        var caption = new WordCaptionOptions { Position = imported.TableCaptionPosition };
        Assert.Throws<ArgumentOutOfRangeException>(() => document.AddCaption(table, caption));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.AddCaption(figure, caption));
        Assert.Equal(before, document.Paragraphs.Select(p => p.Text).ToArray());
    }

    private static MarkdownDocument ParseMetadata() {
        var options = MarkdownLoadOptions.CreateOfficeIMOProfile();
        options.FrontMatter = true;
        options.Abbreviations = true;
        return MarkdownDocument.Parse("---\ntitle: Report\n---\n\nHTML text\n\n*[HTML]: Hyper Text Markup Language\n", options);
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public void MarkdownMetadataSettingsAreIndependent(bool header, bool definitions) {
        var output = ParseMetadata().ToMarkdown(new MarkdownSaveOptions {
            FrontMatterRendering = header ? MarkdownMetadataRenderingMode.Preserve : MarkdownMetadataRenderingMode.Omit,
            AbbreviationDefinitionRendering = definitions ? MarkdownMetadataRenderingMode.Preserve : MarkdownMetadataRenderingMode.Omit
        });
        Assert.Contains("HTML text", output);
        Assert.Equal(header, output.Contains("title:", StringComparison.Ordinal));
        Assert.Equal(definitions, output.Contains("*[HTML]:", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void InvalidMarkdownMetadataPoliciesFailRegardlessOfContent(bool hasMetadata) {
        var document = hasMetadata ? ParseMetadata() : MarkdownDocument.Parse("Plain text");
        var invalid = (MarkdownMetadataRenderingMode)42;
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ToMarkdown(new MarkdownSaveOptions { FrontMatterRendering = invalid }));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ToMarkdown(new MarkdownSaveOptions { AbbreviationDefinitionRendering = invalid }));
    }

    [Fact]
    public void RepeatingSectionAndFormExposeTheSameOrderedItemsIncludingBlankPlaceholder() {
        using var document = WordDocument.Create();
        var section = document.AddParagraph().AddRepeatingSection(tag: "Items");
        section.TextItems(new[] { "Last", "First", "Last" });
        Assert.Equal(new[] { "Last", "First", "Last" }, section.TextItems);
        Assert.Equal(section.TextItems, Assert.IsAssignableFrom<IReadOnlyList<string>>(document.ExtractContentControlValues()["Items"]));
        section.TextItems(Array.Empty<string>());
        Assert.Equal(string.Empty, Assert.Single(section.TextItems));
        Assert.Equal(string.Empty, Assert.Single(Assert.IsAssignableFrom<IReadOnlyList<string>>(document.ExtractContentControlValues()["Items"])));
    }
}
