using OfficeIMO.Drawing;
using OfficeIMO.Markdown;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Workflows.Tests;

public sealed class MarkdownPowerPointTextTests {
    [Fact]
    public async Task BlocksWithoutASlideEquivalentKeepTheirWords() {
        using MarkdownDocument source = MarkdownDocument.Parse("""
            # Title

            ```csharp
            if (ready)
                Run();
            ```

            > [!WARNING]
            > Callout body

            <div><p>Block <b>markup</b></p><p hidden>Hidden words</p><p hidden style="display:none;display:block">Shown again</p></div>

            <x-panel>Custom element</x-panel>

            - Item

              > Quote in item

            A note.[^1]

            [^1]: Note body
            """);

        using var output = new MemoryStream();
        await source.SaveAsPowerPointAsync(output, new MarkdownPowerPointExportOptions { BlockquotesAsNotes = false });

        output.Position = 0;
        using PowerPointDocument deck = PowerPointDocument.Load(output);
        string text = string.Join("\n", deck.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text));
        foreach (string shown in new[] { "if (ready)", "    Run();", "Warning", "Callout body", "Block markup", "Custom element", "Shown again", "Quote in item", "Note body" }) {
            Assert.Contains(shown, text, StringComparison.Ordinal);
        }
        foreach (string placeholder in new[] { "RawMarkdown", "<div>", "Hidden words", "[!WARNING]" }) Assert.DoesNotContain(placeholder, text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<video controls src=\"clip.mp4\">Fallback</video>")]
    [InlineData("<fieldset><video src=\"clip.mp4\"></video><p>Visible</p></fieldset>")]
    [InlineData("$$\n\\frac{a}{b}\n$$")]
    public async Task ContentSlidesCannotShowIsReportedAsLoss(string block) {
        using MarkdownDocument source = MarkdownDocument.Parse("# Title\n\n" + block + "\n", new MarkdownLoadOptions { Math = true });

        await Assert.ThrowsAsync<OfficeConversionException>(() => source.ToPowerPointAsync(new MarkdownPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public async Task ReplacedControlCharactersAreReportedAsLossAndKeepTheTitle() {
        using MarkdownDocument source = MarkdownDocument.Parse("---\ntitle: Shown\n---\n\nBody\u0001text", new MarkdownLoadOptions { FrontMatter = true });
        var options = new MarkdownPowerPointExportOptions { IncludeFrontMatter = true, ReaderOptions = new MarkdownLoadOptions { FrontMatter = false } };

        var converted = await source.ToPowerPointAsync(options);
        using PowerPointDocument deck = converted.Value;
        Assert.True(converted.Report.HasLoss);
        Assert.Contains(deck.Slides.SelectMany(slide => slide.TextBoxes), box => box.Text == "Shown");

        options.LossPolicy = OfficeLossPolicy.Fail;
        await Assert.ThrowsAsync<OfficeConversionException>(() => source.ToPowerPointAsync(options));
    }
}
