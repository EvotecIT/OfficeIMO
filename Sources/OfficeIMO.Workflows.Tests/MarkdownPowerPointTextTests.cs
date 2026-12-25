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

            <div><p>Block <b>markup</b></p></div>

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
        foreach (string shown in new[] { "if (ready)", "    Run();", "Warning", "Callout body", "Block markup", "Quote in item", "Note body" }) {
            Assert.Contains(shown, text, StringComparison.Ordinal);
        }
        foreach (string placeholder in new[] { "RawMarkdown", "<div>", "[!WARNING]" }) Assert.DoesNotContain(placeholder, text, StringComparison.Ordinal);
    }
}
