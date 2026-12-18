using System.Text.RegularExpressions;
using OfficeIMO.IWork;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows.IWork;
using Xunit;

namespace OfficeIMO.Workflows.IWork.Tests;

public sealed partial class IWorkWorkflowTests {
    [Fact]
    public async Task Numbers_PDF_retries_with_worksheet_pagination_when_positioned_dimensions_clip_cell_text() {
        using var files = new Files("numbers", "pdf");
        IWorkNumbersDocument document = IWorkNumbersDocument.Create();
        IWorkNumbersSheetBuilder sheet = document.AddSheet("Sheet");
        sheet.AddTable(IWorkTableData.Create(1, 1).SetText(1, 1, "WW"), "First",
            columnWidth: OfficeLength.Points(25.25f), rowHeight: OfficeLength.Points(22), fontFamily: "Carlito");
        sheet.AddTable(IWorkTableData.Create(1, 1).SetText(1, 1, "Second"), "Second",
            top: OfficeLength.Points(40), fontFamily: "Carlito");
        File.WriteAllBytes(files.Input, document.ToBytes());
        OfficeWorkflowRequest request = files.Request("numbers-pdf");
        request.RouteOptions = NativePdfSettings();

        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);

        Assert.True(result.Succeeded, result.Summary);
        Assert.Contains(result.Diagnostics, item => item.Code == "conversion-output-reopened");
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.Contains(evidence.Diagnostics, item => item.Code == "IWORK_NUMBERS_PDF_POSITIONED_CONTENT_FALLBACK"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        Assert.DoesNotContain(evidence.Diagnostics, item =>
            item.LossKind is OfficeConversionLossKind.Omission or OfficeConversionLossKind.Failure);
        using var stream = File.OpenRead(files.Output);
        Assert.Equal(new[] { "WW", "Second" }, PdfDocument.Load(stream).Pages.Select(page => page.ExtractText().Trim()));
    }

    [Fact]
    public async Task Numbers_PDF_reports_discarded_position_for_a_single_table() {
        using var files = new Files("numbers", "pdf");
        IWorkNumbersDocument document = IWorkNumbersDocument.Create();
        document.AddSheet("Sheet").AddTable(IWorkTableData.Create(1, 1).SetText(1, 1, "Positioned"),
            left: OfficeLength.Points(60), top: OfficeLength.Points(120), fontFamily: "Carlito");
        File.WriteAllBytes(files.Input, document.ToBytes());
        OfficeWorkflowRequest request = files.Request("numbers-pdf");
        request.RouteOptions = NativePdfSettings();

        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);

        Assert.True(result.Succeeded, result.Summary);
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.Contains(evidence.Diagnostics, item => item.Code == "IWORK_NUMBERS_WORKSHEET_LAYOUT_APPROXIMATED"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        using var stream = File.OpenRead(files.Output);
        Assert.Equal("Positioned", Assert.Single(PdfDocument.Load(stream).Pages).ExtractText().Trim());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Numbers_16_PDF_preserves_both_grids_and_their_relative_positions_when_they_fit(bool fits) {
        string corpus = Path.Combine(AppContext.BaseDirectory, "Corpus");
        using var files = new Files("numbers", "pdf");
        File.Copy(Path.Combine(corpus, "inventory.numbers"), files.Input, overwrite: true);
        OfficeWorkflowRequest request = files.Request("numbers-pdf");
        var settings = NativePdfSettings();
        settings.NumbersPdfOptions.PageSize = new OfficePageSize(OfficeLength.Points(612), OfficeLength.Points(fits ? 792 : 300));
        request.RouteOptions = settings;

        OfficeWorkflowResult result = await IWorkWorkflow.CreateRunner().RunAsync(request);

        Assert.True(result.Succeeded, result.Summary + "; " + string.Join("; ",
            result.ConversionEvidence?.Diagnostics.Select(item => item.Code + ": " + item.Message) ?? []));
        var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
        Assert.Contains(result.Diagnostics, item => item.Code == "conversion-output-reopened");
        Assert.Contains(evidence.Diagnostics, item => item.Code == "IWORK_NUMBERS_PDF_NATIVE_PRINT_LAYOUT_APPROXIMATED");
        Assert.Contains(evidence.Diagnostics, item => item.Code == "IWORK_NUMBERS_PDF_TABLE_TITLES_UNASSESSED"
            && item.LossKind == OfficeConversionLossKind.Unassessed);
        Assert.Contains(evidence.Diagnostics, item => item.Code == (fits
            ? "worksheet-positioned-canvas" : "worksheet-positioned-canvas-fallback"));

        byte[] output = File.ReadAllBytes(files.Output);
        if (Environment.GetEnvironmentVariable("OFFICEIMO_PDF_VISUAL_OUTPUT") is { Length: > 0 } visual) {
            Directory.CreateDirectory(visual);
            File.WriteAllBytes(Path.Combine(visual, fits ? "inventory-positioned.pdf" : "inventory-paginated.pdf"), output);
        }
        using var outputStream = new MemoryStream(output);
        PdfDocument pdf = PdfDocument.Load(outputStream);
        Assert.Equal(fits ? 1 : 2, pdf.Pages.Count);
        string[] inputs = ["Item", "Count", "Unit cost", "Pens", "3", "2", "Pads", "5", "4", "Shelf A"];
        string[] totals = ["Metric", "Result", "Items", "8", "Value", "26"];
        var spans = pdf.Pages[0].GetTextSpans();
        var totalSpans = pdf.Pages[fits ? 0 : 1].GetTextSpans();
        Assert.All(inputs, value => Assert.Single(spans, span => span.Text.Trim() == value));
        Assert.All(totals, value => Assert.Single(totalSpans, span => span.Text.Trim() == value));

        if (fits) {
            using var referenceStream = File.OpenRead(Path.Combine(corpus, "apple-inventory.pdf"));
            var nativePage = Assert.Single(PdfDocument.Load(referenceStream).Pages);
            var nativeSpans = nativePage.GetTextSpans();
            Assert.All(inputs.Concat(totals).Where(value => value != "Unit cost"),
                value => Assert.Single(nativeSpans, span => span.Text.Trim() == value));
            Assert.Contains("Unit cost", Regex.Replace(nativePage.ExtractText(), @"\s+", " "));
            AssertOffset("Item", "Count", 0.25);
            AssertOffset("Metric", "Result", 0.25);
            AssertOffset("Item", "Metric", 0.5);
            AssertOffset("Item", "Shelf A", 1.5);
            AssertOffset("Metric", "Value", 1.5);

            void AssertOffset(string first, string second, double tolerance) {
                var a = Assert.Single(spans, span => span.Text.Trim() == first);
                var b = Assert.Single(spans, span => span.Text.Trim() == second);
                var nativeA = Assert.Single(nativeSpans, span => span.Text.Trim() == first);
                var nativeB = Assert.Single(nativeSpans, span => span.Text.Trim() == second);
                Assert.InRange(Math.Abs((b.X - a.X) - (nativeB.X - nativeA.X)), 0D, tolerance);
                Assert.InRange(Math.Abs((b.Y - a.Y) - (nativeB.Y - nativeA.Y)), 0D, tolerance);
            }
        }
    }
}
