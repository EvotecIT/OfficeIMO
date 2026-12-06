using OfficeIMO.Pdf;
using OfficeIMO.Workflows.IWork;
using Xunit;

namespace OfficeIMO.Workflows.IWork.Tests;

public sealed partial class IWorkWorkflowTests {
    [Fact]
    public async Task Native_Pages_running_story_Pdf_preserves_left_center_and_right_anchors() {
        const string fixture = "pages-positioned-running-stories-v16";
        string corpus = Path.Combine(AppContext.BaseDirectory, "Corpus");
        using var files = new Files("pages", "pdf");
        File.Copy(Path.Combine(corpus, fixture + ".pages"), files.Input, overwrite: true);
        OfficeWorkflowRequest request = files.Request("pages-pdf");
        request.RegisteredConversionSettings = NativePdfSettings();

        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);
        Assert.True(result.Succeeded, result.Summary + " " + string.Join(" ",
            result.ConversionEvidence?.Diagnostics.Select(item => item.Code + " " + item.Message) ?? []));
        using var pdf = PdfDocument.Load(files.Output, new PdfLoadOptions { IncludeArtifactText = true });
        using var apple = PdfDocument.Load(Path.Combine(corpus, fixture + ".pdf"));
        PdfReadPage actual = Assert.Single(pdf.Pages);
        var actualSpans = actual.GetTextSpans();
        var appleSpans = Assert.Single(apple.Pages).GetTextSpans();
        Assert.Contains("Pages running-story layout reference", actual.ExtractText());

        foreach (var (label, fraction) in new[] {
            ("HeaderLeft", 0d), ("HeaderCenter", 0.5d), ("HeaderRight", 1d),
            ("FooterCenter", 0.5d), ("FooterRight", 1d)
        }) {
            PdfTextSpan expected = Assert.Single(appleSpans, span => span.Text == label);
            PdfTextSpan saved = Assert.Single(actualSpans, span => span.Text == label);
            double anchorDelta = saved.X + fraction * saved.Advance - (expected.X + fraction * expected.Advance);
            Assert.InRange(anchorDelta, -2, 2);
        }
        double headerY = Assert.Single(actualSpans, span => span.Text == "HeaderLeft").Y;
        double footerY = Assert.Single(actualSpans, span => span.Text == "FooterCenter").Y;
        Assert.All(actualSpans.Where(span => span.Text.StartsWith("Header", StringComparison.Ordinal)),
            span => Assert.InRange(span.Y - headerY, -0.5, 0.5));
        Assert.All(actualSpans.Where(span => span.Text.StartsWith("Footer", StringComparison.Ordinal)),
            span => Assert.InRange(span.Y - footerY, -0.5, 0.5));
    }
}
