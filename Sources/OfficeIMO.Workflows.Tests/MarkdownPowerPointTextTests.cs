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

            <div><p>Block <b>markup</b></p><p hidden>Hidden words</p></div>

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
        foreach (string shown in new[] { "if (ready)", "    Run();", "Warning", "Callout body", "Block markup", "Custom element", "Quote in item", "Note body" }) {
            Assert.Contains(shown, text, StringComparison.Ordinal);
        }
        foreach (string placeholder in new[] { "RawMarkdown", "<div>", "Hidden words", "[!WARNING]" }) Assert.DoesNotContain(placeholder, text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task AVideoInRawHtmlIsReportedAsLoss() {
        using MarkdownDocument source = MarkdownDocument.Parse("# Title\n\n<video controls src=\"clip.mp4\">Fallback</video>\n");

        await Assert.ThrowsAsync<OfficeConversionException>(() => source.ToPowerPointAsync(new MarkdownPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }
}
