using System.Security.Cryptography;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows.IWork;
using Xunit;

namespace OfficeIMO.Workflows.IWork.Tests;

public sealed partial class IWorkWorkflowTests {
    [Fact]
    public async Task Native_Numbers_PDF_retains_padded_cells_in_canvas_and_rejects_layouts_that_cannot_render_them() {
        using var files = new Files("numbers", "pdf");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Corpus", "numbers-table-borders-v14.5.numbers"), files.Input, overwrite: true);
        string hash = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(files.Input)));
        OfficeWorkflowRequest request = files.Request("numbers-pdf");
        var settings = NativePdfSettings();
        request.RegisteredConversionSettings = settings;
        var runner = IWorkWorkflow.CreateRunner();
        var complete = await runner.RunAsync(request);
        Assert.True(complete.Succeeded, complete.Summary);
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(complete.ConversionEvidence);
        Assert.True(evidence.Facts["partialEditableReconstruction"] == "False",
            string.Join(", ", evidence.Diagnostics.Select(item => item.Code + " (" + item.LossKind + ")")));
        Assert.DoesNotContain(evidence.Diagnostics, item => item.Code.StartsWith("IWORK_NUMBERS_CELL_PADDING_", StringComparison.Ordinal)
            || item.LossKind is OfficeConversionLossKind.Omission or OfficeConversionLossKind.Failure);
        using (var stream = File.OpenRead(files.Output)) {
            PdfDocument saved = PdfDocument.Load(stream);
            Assert.Single(saved.Pages);
            Assert.Contains("Corner", saved.Pages[0].ExtractText());
        }

        request.ConflictPolicy = OfficePublicationPolicy.Replace;
        byte[] published = File.ReadAllBytes(files.Output);
        settings.NumbersPdfOptions.WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable;
        var unsupportedLayout = await runner.RunAsync(request);
        Assert.False(unsupportedLayout.Succeeded);
        Assert.Contains("padding", unsupportedLayout.Summary, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(published, File.ReadAllBytes(files.Output));

        settings.ConversionOptions.AllowPartialEditableReconstruction = true;
        var result = await runner.RunAsync(request);
        Assert.False(result.Succeeded);
        Assert.Contains("complete editable reconstruction", result.Summary);
        Assert.Equal(published, File.ReadAllBytes(files.Output));
        Assert.Equal(hash, Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(files.Input))));
        Assert.Empty(Directory.GetFiles(files.Root, "*.tmp"));
    }

    [Fact]
    public async Task Native_Numbers_border_XLSX_reports_padding_approximation_without_losing_source_rows() {
        using var files = new Files("numbers", "xlsx");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Corpus", "numbers-table-borders-v14.5.numbers"), files.Input, overwrite: true);
        string hash = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(files.Input)));
        var result = await IWorkWorkflow.CreateRunner().RunAsync(files.Request("numbers-xlsx"));
        Assert.True(result.Succeeded, result.Summary);
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.True(evidence.Facts["partialEditableReconstruction"] == "False",
            string.Join(", ", evidence.Diagnostics.Select(item => item.Code + " (" + item.LossKind + ")")));
        Assert.Equal("3", evidence.Facts["sourceUnitCount"]);
        Assert.Equal("3", evidence.Facts["reconstructedSourceUnitCount"]);
        Assert.Equal("0", evidence.Facts["omittedSourceUnitCount"]);
        Assert.Equal("0", evidence.Facts["unassessedSourceUnitCount"]);
        Assert.Contains(evidence.Diagnostics, d => d.Code == "IWORK_NUMBERS_CELL_PADDING_APPROXIMATED"
            && d.LossKind == OfficeConversionLossKind.Approximation);
        Assert.DoesNotContain(evidence.Diagnostics, d => d.Code == "IWORK_TABLE_BORDERS_UNSUPPORTED"
            || d.LossKind == OfficeConversionLossKind.Failure);
        Assert.Contains(result.Diagnostics, d => d.Code == "conversion-output-reopened");
        Assert.Equal(hash, Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(files.Input))));
        Assert.Empty(Directory.GetFiles(files.Root, "*.tmp"));
    }
}
