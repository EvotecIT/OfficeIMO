using OfficeIMO.OneNote.Markdown;
using OfficeIMO.OneNote.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Tests;

public sealed class OneNotePdfVisualScenarioTests {
    [Fact]
    public void OneNoteSemanticDocumentScenarioProducesArtifactAndExplicitLossWarnings() {
        var section = new OneNoteSection { Name = "OneNote semantic PDF proof" };
        var page = new OneNotePage { Title = "Positioned planning page", WidthHalfInches = 640, HeightHalfInches = 480 };
        var outline = new OneNoteOutline {
            Layout = new OneNoteLayout { XHalfInches = 96, YHalfInches = 72, WidthHalfInches = 360, HeightHalfInches = 160 }
        };
        var paragraph = new OneNoteParagraph();
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Positioned note body" });
        outline.Children.Add(paragraph);
        page.Outlines.Add(outline);
        page.DirectContent.Add(new OneNoteImage {
            FileName = "diagram.png",
            AltText = "Unresolved planning diagram",
            MediaType = "image/png",
            Payload = OneNoteBinaryPayload.FromBytes(new byte[] { 1, 2, 3 })
        });
        section.Pages.Add(page);

        var result = section.ConvertToPdfWithEvidence(null, default);
        byte[] pdf = result.ToBytes();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();
        OneNoteMarkdownConversionReport projection = Assert.IsType<OneNoteMarkdownConversionReport>(
            Assert.Single(result.SourceConversionReports));

        Assert.Contains("OneNote semantic PDF proof", text);
        Assert.Contains("Positioned note body", text);
        Assert.Contains(projection.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_CANVAS_FLATTENED");
        Assert.Contains(projection.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER");

        string? outputDirectory = Environment.GetEnvironmentVariable("OFFICEIMO_PDF_VISUAL_REVIEW_OUTPUT");
        if (!string.IsNullOrWhiteSpace(outputDirectory)) {
            Directory.CreateDirectory(outputDirectory!);
            File.WriteAllBytes(Path.Combine(outputDirectory!, "onenote-semantic-document.pdf"), pdf);
        }
    }
}
