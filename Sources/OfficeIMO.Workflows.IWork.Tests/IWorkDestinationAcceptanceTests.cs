using OfficeIMO.IWork;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows.IWork;
using Xunit;

namespace OfficeIMO.Workflows.IWork.Tests;

public sealed partial class IWorkWorkflowTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Known_destination_omission_requires_partial_acceptance_before_publication(bool allowPartial) {
        using var files = new Files("numbers", "xlsx");
        WriteAsymmetricNumbersPadding(files.Input, 4);
        Assert.True(IWorkSourceDocument.Load(files.Input).ReadNumbers().HasEditableContent);
        var request = files.Request("numbers-xlsx");
        request.RegisteredConversionSettings = allowPartial ? new IWorkWorkflowSettings {
            ConversionOptions = new IWorkConversionOptions { AllowPartialEditableReconstruction = true }
        } : null;

        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);

        Assert.Equal(allowPartial, result.Succeeded);
        Assert.Equal(allowPartial, File.Exists(files.Output));
        if (allowPartial) {
            var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
            Assert.Equal("True", evidence.Facts["partialEditableReconstruction"]);
            Assert.Contains(evidence.Diagnostics, diagnostic =>
                diagnostic.Code == "IWORK_NUMBERS_CELL_PADDING_OMITTED" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            using var reopened = OfficeIMO.Excel.ExcelDocument.Load(files.Output);
            Assert.Equal(42d, reopened.Sheets[0].Cell(1, 1).GetValue<double>());
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "conversion-output-reopened");
        } else {
            Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "conversion-output-reopened");
        }
    }

    [Fact]
    public async Task Numbers_PDF_preserves_asymmetric_source_padding_in_saved_text_geometry() {
        double withoutInset = await Render(0);
        double withInset = await Render(8);
        Assert.InRange(withoutInset - withInset, 7.99, 8.01);

        static async Task<double> Render(float inset) {
            using var files = new Files("numbers", "pdf");
            WriteAsymmetricNumbersPadding(files.Input, inset);
            var request = files.Request("numbers-pdf");
            request.RegisteredConversionSettings = NativePdfSettings();

            var result = await IWorkWorkflow.CreateRunner().RunAsync(request);

            Assert.True(result.Succeeded, result.Summary);
            using var saved = File.OpenRead(files.Output);
            var page = Assert.Single(PdfDocument.Load(saved).Pages);
            return Assert.Single(page.GetTextSpans(), span => span.Text == "42").X;
        }
    }

    private static void WriteAsymmetricNumbersPadding(string path, float rightInset) {
        byte[] cell = new byte[24]; cell[0] = 5; cell[1] = 2; cell[8] = 0x22; cell[20] = 1;
        BitConverter.GetBytes(42d).CopyTo(cell, 12);
        byte[] row = Join(V(1, 0), V(2, 1), B(6, cell), B(7, [0, 0]));
        byte[] store = Join(R(5, 13), B(3, B(1, Join(V(1, 0), R(2, 12)))));
        byte[] padding = Join(U((ulong)((3 << 3) | 5)), BitConverter.GetBytes(rightInset));
        byte[] records = Join(
            A(1, 1, R(1, 2)), A(2, 2, Join(B(1, System.Text.Encoding.UTF8.GetBytes("Sheet")), R(2, 10))),
            A(10, 6000, R(2, 11)), A(11, 6001, Join(V(6, 1), V(7, 1), B(4, store))),
            A(12, 6002, Join(V(1, 1), V(2, 0), V(3, 1), V(4, 1), B(5, row), V(6, 5), V(7, 1))),
            A(13, 6005, Join(V(1, 4), B(3, Join(V(1, 1), R(4, 30))))),
            A(30, 6004, B(11, B(9, padding))));
        WritePackage(path, records);
    }
}
