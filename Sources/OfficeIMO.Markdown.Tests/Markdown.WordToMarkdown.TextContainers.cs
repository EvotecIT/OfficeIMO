using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordToMarkdownTextContainerTests {
    [Fact]
    public void ToMarkdown_KeepsTheTextOfEveryContainer() {
        using var stream = new MemoryStream(WordTextContainers.Create());
        using WordDocument document = WordDocument.Load(stream);

        string markdown = document.ToMarkdown(new WordMarkdownExportOptions { IncludeHeadersAndFootersAsSemanticBlocks = true }).ToMarkdown();
        string chunks = string.Join("\n", document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

        Assert.Empty(WordTextContainers.Missing(markdown));
        // Chunks cover the body and notes.
        Assert.Equal(WordTextContainers.HeaderWords, WordTextContainers.Missing(chunks));
    }

    /// <summary>The data of an image larger than a chunk is left out before the text beside it is.</summary>
    [Fact]
    public void ExtractMarkdownChunks_KeepsTheTextBesideALargeImage() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Intro");
        WordParagraph paragraph = document.AddParagraph("Before");
        paragraph.AddImage(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png")), OfficeLength.Points(50), OfficeLength.Points(50));
        paragraph.AddText("After");
        OfficeConversionReport? report = null;

        WordMarkdownChunk[] chunks = document.ExtractMarkdownChunks(new WordMarkdownExportOptions { OnReport = value => report = value },
            new WordMarkdownChunkingOptions { MaxChars = 300 }).ToArray();

        WordMarkdownChunk chunk = Assert.Single(chunks, item => item.Markdown.Contains("After", StringComparison.Ordinal));
        Assert.Contains("Before", chunk.Markdown);
        Assert.NotEmpty(chunk.Warnings!);
        Assert.Contains(report!.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void ToMarkdown_WritesTheTextOfABoxOnceAndKeepsItInChunks() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Beside the box").AddTextBox("Boxed text");

        string markdown = document.ToMarkdown().ToMarkdown();
        string chunks = string.Join("\n", document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

        foreach (string output in new[] { markdown, chunks }) {
            Assert.Contains("Beside the box", output);
            Assert.Equal(2, output.Split(new[] { "Boxed text" }, StringSplitOptions.None).Length);
        }
    }

    [Fact]
    public void ExtractMarkdownChunks_WritesANoteWithSeveralRunsOnce() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body").AddFootnote("First").Paragraphs![^1].AddText(" second").Bold = true;

        string chunks = string.Join("\n", document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

        Assert.Equal(2, chunks.Split(new[] { "First" }, StringSplitOptions.None).Length);
        Assert.Equal(2, chunks.Split(new[] { "second" }, StringSplitOptions.None).Length);
    }
}
