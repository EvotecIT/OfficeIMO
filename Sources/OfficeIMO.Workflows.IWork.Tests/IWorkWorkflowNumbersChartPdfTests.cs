using OfficeIMO.Workflows.IWork;
using Xunit;

namespace OfficeIMO.Workflows.IWork.Tests;

public sealed partial class IWorkWorkflowTests {
    [Fact]
    public async Task Numbers_PDF_rejects_unqualified_chart_appearance_without_replacing_existing_output() {
        string reference = Path.Combine(AppContext.BaseDirectory, "Corpus", "numbers-linked-column-chart-v16.numbers");
        using var files = new Files("numbers", "pdf");
        File.Copy(reference, files.Input, overwrite: true);
        byte[] existing = [1, 2, 3];
        File.WriteAllBytes(files.Output, existing);
        OfficeWorkflowRequest request = files.Request("numbers-pdf");
        request.ConflictPolicy = OfficePublicationPolicy.Replace;
        request.RegisteredConversionSettings = NativePdfSettings();

        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);

        Assert.False(result.Succeeded);
        Assert.Equal(existing, File.ReadAllBytes(files.Output));
        Assert.Equal(2, Directory.GetFiles(files.Root).Length);
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.Contains(evidence.Diagnostics, item => item.Code == "IWORK_NUMBERS_PDF_CHART_UNQUALIFIED"
            && item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Equal("pdf", evidence.Facts["conversionFailureStage"]);
    }
}
