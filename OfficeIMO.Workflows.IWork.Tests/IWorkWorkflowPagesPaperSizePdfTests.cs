using System.Globalization;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows.IWork;
using Xunit;

namespace OfficeIMO.Workflows.IWork.Tests;

public sealed partial class IWorkWorkflowTests {
    [Fact]
    public async Task Native_A4_Pages_PDF_publishes_all_content_with_page_precision_evidence() {
        using var files = new Files("pages", "pdf");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Corpus", "field-notes.pages"), files.Input, overwrite: true);
        OfficeWorkflowRequest request = files.Request("pages-pdf");
        request.RegisteredConversionSettings = NativePdfSettings();

        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);

        Assert.True(result.Succeeded, result.Summary + " " + string.Join(" ",
            result.ConversionEvidence?.Diagnostics.Select(item => item.Code + " " + item.Message) ?? []));
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.Equal("False", evidence.Facts["partialEditableReconstruction"]);
        Assert.Contains(evidence.Diagnostics, item => item.Code == "IWORK_PAGES_DOCX_PRECISION"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Contains(result.Diagnostics, item => item.Code == "conversion-output-reopened");
        using var pdf = PdfDocument.Load(files.Output);
        Assert.Equal(2, pdf.Pages.Count);
        Assert.Contains("Field inventory", pdf.Pages[0].ExtractText());
        Assert.Contains("End of inventory.", pdf.Pages[1].ExtractText());

        string text = string.Concat(pdf.Pages.SelectMany(page => page.ExtractText())
            .Where(character => !char.IsWhiteSpace(character)));
        int nextPosition = 0;
        for (int entry = 1; entry <= 65; entry++) {
            string expected = "Entry" + entry.ToString(CultureInfo.InvariantCulture) + "—Countcheckedagainstthestockcard.";
            int position = text.IndexOf(expected, nextPosition, StringComparison.Ordinal);
            Assert.True(position >= 0, "Missing or out-of-order inventory entry " + entry);
            nextPosition = position + expected.Length;
        }
    }
}
