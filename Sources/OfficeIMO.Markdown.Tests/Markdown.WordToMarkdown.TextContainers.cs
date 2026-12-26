using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Markdown {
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ToMarkdown_WritesTheTextOfABoxOnceAndKeepsItInChunks(bool runBefore) {
        using WordDocument document = WordDocument.Create();
        if (runBefore) document.AddParagraph("Before ").AddText("Beside\nthe box").AddTextBox("Boxed text");
        else document.AddParagraph("Beside\nthe box").AddTextBox("Boxed text");

        string markdown = document.ToMarkdown().ToMarkdown();
        string chunks = string.Join("\n", document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

        foreach (string output in new[] { markdown, chunks }) {
            Assert.Matches(@"Beside(\\|  |<br\s*/?>)\r?\n?the box", output);
            Assert.Equal(2, output.Split(new[] { "Boxed text" }, StringSplitOptions.None).Length);
        }
    }

    [Fact]
    public void ToMarkdown_WritesTheTextOfABoxInACodeParagraphOnce() {
        using WordDocument document = WordDocument.Create();
        WordParagraph code = document.AddParagraph("var a = 1;");
        code.StyleId("CodeLang_csharp");
        code.AddTextBox("Boxed text");

        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.Matches(@"```csharp\s+var a = 1;\s+```\s+Boxed text\s*$", markdown);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ToMarkdown_KeepsTheOtherContentOfARunWithATextBox(bool runBefore) {
        using WordDocument document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Body");
        if (runBefore) run = run.AddText(" more");
        run = run.AddFootnote("Note").Paragraph!;
        run.AddImage(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png")), OfficeLength.Points(50), OfficeLength.Points(50));
        run.AddBreak();
        run.AddTextBox("Boxed text");

        string markdown = document.ToMarkdown().ToMarkdown();
        string chunks = string.Join("\n", document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

        foreach (string output in new[] { markdown, chunks }) {
            Assert.Matches(@"\[\^1\]!\[[^\]]*\]\([^)]*\)[\s\S]*Boxed text", output);
            Assert.Equal(2, output.Split(new[] { "Boxed text" }, StringSplitOptions.None).Length);
        }
    }

    [Fact]
    public void ToMarkdown_WritesAParagraphBeforeTheBoxItStartsWith() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph(" ").AddTextBox("Boxed text");
        document.Paragraphs[0].AddText("After the box");

        string markdown = document.ToMarkdown().ToMarkdown();
        string chunks = string.Join("\n", document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

        foreach (string output in new[] { markdown, chunks }) Assert.Matches(@"^\s*After the box\s+Boxed text\s*$", output);
    }

    /// <summary>A heading with an equation or a text box still names the chunks under it.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExtractMarkdownChunks_KeepsTheHeadingPathOfAHeadingWithOtherContent(bool textBox) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Earlier").Style = WordParagraphStyle.Heading1;
        WordParagraph heading = document.AddParagraph("Energy ");
        heading.Style = WordParagraphStyle.Heading1;
        if (textBox) heading.AddTextBox("Boxed text");
        else heading.AddEquation(OfficeIMO.Drawing.OfficeMath.Identifier("E"));
        document.AddParagraph(new string('x', 280));

        WordMarkdownChunk last = document.ExtractMarkdownChunks(chunking: new WordMarkdownChunkingOptions { MaxChars = 300 }).Last();

        Assert.Equal("Energy", last.Location.HeadingPath);
    }

    [Fact]
    public void ExtractMarkdownChunks_WritesANoteWithSeveralRunsOnce() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body").AddFootnote("First").Paragraphs!.Last().AddText(" second").Bold = true;

        string chunks = string.Join("\n", document.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

        Assert.Equal(2, chunks.Split(new[] { "First" }, StringSplitOptions.None).Length);
        Assert.Equal(2, chunks.Split(new[] { "second" }, StringSplitOptions.None).Length);
    }
}
