using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Workflows.Tests;

public sealed class PrintInputTests {
    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    public async Task ImageProducesOneSheetWithItsOriginalProportionsAndColor(OfficeImageExportFormat format) {
        byte[] image = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(80, 40, OfficeColor.Blue), format);
        using var source = new ForwardOnly(image);
        var prepared = await new PrintService().PrepareAsync(PrintRequest.FromImage(source, "queue"));
        Assert.True(source.CanRead);
        var placement = Assert.Single(Assert.Single(prepared.Job.Plan.Sheets).Placements);
        Assert.Equal(2, placement.Width / placement.Height, 2);
        var preview = prepared.Job.RenderSheet(1, 72, default);
        Assert.True(OfficeRasterImageDecoder.TryDecode(preview.GetPng(), new OfficeRasterDecodeOptions(), out var raster, out _));
        var center = raster!.GetPixel(preview.Width / 2, preview.Height / 2);
        Assert.True(center.B > 240 && center.R < 15);
    }

    [Fact]
    public async Task InputLimitsAndCancellationApplyBeforeSubmission() {
        var service = new PrintService();
        using var image = new MemoryStream(OfficePngWriter.Encode(new OfficeRasterImage(40, 20, OfficeColor.Blue)));
        image.Position = 3;
        var request = PrintRequest.FromImage(image, "queue");
        request.JobOptions = new PrintJobOptions { MaximumPixelsPerImage = 799 };
        await Assert.ThrowsAsync<InvalidDataException>(() => service.PrepareAsync(request));
        Assert.Equal(3, image.Position);
        request.JobOptions = new PrintJobOptions { MaximumContentBytes = 10 };
        await Assert.ThrowsAsync<InvalidDataException>(() => service.PrepareAsync(request));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => service.PrepareAsync(request, new CancellationToken(true)));
        Assert.Equal(3, image.Position);
    }

    [Fact]
    public async Task ForwardOnlyConversionStopsAtTheFirstByteOverTheLimit() {
        using var source = new ForwardOnly(new byte[4096]);
        var request = PrintRequest.FromStream(source, OfficeDocumentFormat.Text, "queue");
        request.Conversion = new OfficeConversionOptions { MaximumInputBytes = 32 };
        await Assert.ThrowsAsync<InvalidDataException>(() => new PrintService().PrepareAsync(request));
        Assert.Equal(33, source.Position);
    }

    [Fact]
    public async Task ProtectedDocumentsRetainTheirPrintRestrictions() {
        var encryption = new PdfStandardEncryptionOptions("reader") {
            OwnerPassword = "owner", AllowedPermissions = PdfStandardPermissions.None
        };
        using var original = PdfDocument.Create(new PdfCreateOptions().Encryption(encryption))
            .Paragraph(p => p.AddText("Restricted"));
        using var source = new MemoryStream(original.ToBytes());
        var request = PrintRequest.FromPdf(source, "queue");
        request.Layout.PdfPassword = "reader";
        var service = new PrintService();
        await Assert.ThrowsAsync<PdfPermissionDeniedException>(() => service.PrepareAsync(request));
        using var opened = PdfDocument.Load(source, new PdfLoadOptions { Password = "reader" });
        await Assert.ThrowsAsync<PdfPermissionDeniedException>(() => service.PrepareAsync(PrintRequest.FromDocument(opened, "queue")));
    }

    [Fact]
    public async Task PreparedContentSurvivesItsSourceAndDoesNotReopenAPath() {
        var service = new PrintService();
        var text = await service.PrepareAsync(PrintRequest.FromText("Sample invoice", "queue"));
        Assert.NotNull(text.Conversion);
        PreparedPrint prepared;
        using (var stream = text.Job.OpenContent()) {
            stream.Position = 7;
            var input = PrintRequest.FromPdf(stream, "queue");
            prepared = await service.PrepareAsync(input);
            Assert.Equal(7, stream.Position);
            using var document = PdfDocument.Load(stream);
            var live = await service.PrepareAsync(PrintRequest.FromDocument(document, "queue"));
            Assert.Single(live.Job.Plan.Sheets);
            Assert.NotEmpty(document.ToBytes());
        }
        using var content = new MemoryStream();
        using var output = prepared.Job.OpenContent();
        output.CopyTo(content);
        Assert.Contains("Sample invoice", PdfReadDocument.Open(content.ToArray()).ExtractText());
    }

    [Fact]
    public async Task LiveOfficeDocumentsRenderUnsavedContentAndStayEditable() {
        using var word = Word.WordDocument.Create();
        word.AddParagraph("Word");
        using var book = Excel.ExcelDocument.Create();
        book.AddSheet("Data").Cell(1, 1).Value("Workbook");
        var themed = PrintRequest.FromDocument(book, "queue");
        themed.Conversion = new OfficeConversionOptions { Theme = OfficeTheme.Modern };
        await Assert.ThrowsAsync<NotSupportedException>(() => new PrintService().PrepareAsync(themed));
        using var slides = PowerPoint.PowerPointDocument.Create();
        slides.AddSlide().AddTextBox("Presentation");
        var service = new PrintService();
        foreach (var (request, expected) in new[] {
            (PrintRequest.FromDocument(word, "queue"), "Word"),
            (PrintRequest.FromDocument(book, "queue"), "Workbook"),
            (PrintRequest.FromDocument(slides, "queue"), "Presentation")
        }) {
            var prepared = await service.PrepareAsync(request);
            Assert.NotNull(prepared.Conversion);
            Assert.Single(prepared.Job.Plan.Sheets);
            using var output = prepared.Job.OpenContent();
            using var content = new MemoryStream();
            output.CopyTo(content);
            Assert.Contains(expected, PdfReadDocument.Open(content.ToArray()).ExtractText());
        }
        word.AddParagraph("More");
        book.AddSheet("Another");
        slides.AddSlide();
    }

    [Fact]
    public async Task ReceiptKeepsTheSubmittingQueueAndJobEvenWhenTheDefaultDiffers() {
        var service = new QueueService();
        Assert.Null(await service.GetDefaultPrinterAsync());
        service.Default = true;
        Assert.Equal("other", (await service.GetDefaultPrinterAsync())!.Name);
        var receipt = new PrintSubmission("queue", "42", 1, 1, null);
        var expected = new PrintJobSnapshot("queue", "42", PrintJobState.Completed);
        Assert.Equal(expected, await service.GetJobAsync(receipt));
        Assert.Equal(expected, await service.WaitForJobAsync(receipt, TimeSpan.FromSeconds(5)));
        var changes = new List<PrintJobSnapshot>();
        await foreach (var state in service.WatchJobAsync(receipt, TimeSpan.FromSeconds(5))) changes.Add(state);
        Assert.Equal("42", Assert.Single(changes).JobId);
        Assert.Equal(expected with { State = PrintJobState.Canceled }, await service.CancelJobAsync(receipt));
    }

    private sealed class ForwardOnly(byte[] data) : MemoryStream(data) {
        public override bool CanSeek => false;
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    }

    private sealed class QueueService : IPrintService {
        public bool Default { get; set; }
        public Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyList<PrinterInfo>>([new("queue", false, false), new("other", Default, false)]);
        public Task<PrintJobSnapshot> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintJobSnapshot(printerName, jobId, PrintJobState.Completed));
        public Task<PrintJobSnapshot> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintJobSnapshot(printerName, jobId, PrintJobState.Canceled));
        public Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrinterStatus(printerName, PrinterState.Idle));
        public Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) => throw new NotSupportedException();
    }
}
