using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Printing.Tests;

public sealed class PrintInputTests {
    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    public async Task ImageProducesOneSheetWithItsOriginalProportionsAndColor(OfficeImageExportFormat format) {
        byte[] image = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(80, 40, OfficeColor.Blue), format);
        using var source = new ForwardOnly(image);
        var prepared = await new QueueService().PrepareAsync(PrintRequest.FromStream(source, "queue"));
        Assert.True(source.CanRead);
        var placement = Assert.Single(Assert.Single(prepared.Job.Plan.Sheets).Placements);
        Assert.Equal(2, placement.Width / placement.Height, 2);
        var preview = prepared.Job.RenderSheet(1, 72, default);
        Assert.True(OfficeRasterImageDecoder.TryDecode(preview.ToBytes(), new OfficeRasterDecodeOptions(), out var raster, out _));
        var center = raster!.GetPixel(preview.Width / 2, preview.Height / 2);
        Assert.True(center.B > 240 && center.R < 15);
    }

    [Fact]
    public async Task AnImageWhoseMetadataMentionsAPdfHeaderPrintsAsAnImage() {
        byte[] jpeg = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(80, 40, OfficeColor.Blue), OfficeImageExportFormat.Jpeg);
        byte[] comment = System.Text.Encoding.ASCII.GetBytes("Exported from %PDF-1.7");
        byte[] segment = [0xFF, 0xFE, 0, (byte)(comment.Length + 2), .. comment];
        using var source = new MemoryStream([.. jpeg.Take(2), .. segment, .. jpeg.Skip(2)]);
        var prepared = await new QueueService().PrepareAsync(PrintRequest.FromStream(source, "queue"));
        Assert.Single(prepared.Job.Plan.Sheets);
    }

    [Fact]
    public async Task InputLimitsAndCancellationApplyBeforeSubmission() {
        var service = new QueueService();
        using var image = new MemoryStream(OfficePngWriter.Encode(new OfficeRasterImage(40, 20, OfficeColor.Blue)));
        image.Position = 3;
        var request = PrintRequest.FromStream(image, "queue");
        request.JobOptions = new PrintJobOptions { MaxPixelsPerImage = 799 };
        Assert.Equal("MaxPixelsPerImage", (await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => service.PrepareAsync(request))).LimitName);
        Assert.Equal(3, image.Position);
        request.JobOptions = new PrintJobOptions { MaxContentBytes = 10 };
        Assert.Equal(PrinterFailureReason.UnsupportedDocument, (await Assert.ThrowsAsync<PrinterException>(() => service.PrepareAsync(request))).Reason);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => service.PrepareAsync(request, new CancellationToken(true)));
        Assert.Equal(3, image.Position);
    }

    [Fact]
    public async Task ProtectedDocumentsRetainTheirPrintRestrictions() {
        var encryption = new PdfStandardEncryptionOptions("reader") {
            OwnerPassword = "owner", AllowedPermissions = PdfStandardPermissions.None
        };
        using var original = PdfDocument.Create(new PdfCreateOptions().Encryption(encryption))
            .Paragraph(p => p.AddText("Restricted"));
        using var source = new MemoryStream(original.ToBytes());
        var request = PrintRequest.FromStream(source, "queue");
        request.PdfPassword = "reader";
        var service = new QueueService();
        await Assert.ThrowsAsync<PdfPermissionDeniedException>(() => service.PrepareAsync(request));
        using var opened = PdfDocument.Load(source, new PdfLoadOptions { Password = "reader" });
        await Assert.ThrowsAsync<PdfPermissionDeniedException>(() => service.PrepareAsync(opened.ToPrintRequest("queue")));

        // The owner password prints, and so does a caller who takes responsibility for the restriction.
        request.PdfPassword = "owner";
        Assert.Single((await service.PrepareAsync(request)).Job.Plan.Sheets);
        request.PdfPassword = "reader";
        request.PermissionPolicy = PdfPermissionPolicy.IgnoreRestrictions;
        Assert.Single((await service.PrepareAsync(request)).Job.Plan.Sheets);
    }

    [Fact]
    public async Task PreparedContentSurvivesItsSourceAndDoesNotCloseAnOpenDocument() {
        var service = new QueueService();
        PreparedPrint prepared;
        using (var stream = new MemoryStream(PdfDocument.Create(d => d.Page(page => page.Content(content => content.Paragraph("Sample invoice")))).ToBytes())) {
            stream.Position = 7;
            prepared = await service.PrepareAsync(PrintRequest.FromStream(stream, "queue"));
            Assert.Equal(7, stream.Position);
            using var document = PdfDocument.Load(stream);
            Assert.Single((await service.PrepareAsync(document.ToPrintRequest("queue"))).Job.Plan.Sheets);
            Assert.NotEmpty(document.ToBytes());
        }
        using var content = new MemoryStream();
        using var output = prepared.Job.OpenContent();
        output.CopyTo(content);
        Assert.Contains("Sample invoice", PdfReadDocument.Open(content.ToArray()).ExtractText());
    }

    [Fact]
    public async Task AFilePrintsOnTheDefaultPrinterAndItsPaperUnderItsOwnName() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-" + Guid.NewGuid().ToString("N") + ".pdf");
        PdfDocument.Create(d => d.Page(page => page.Size(OfficePageSizes.A4))).Save(path);
        try {
            var service = new QueueService();
            PrinterException none = await Assert.ThrowsAsync<PrinterException>(() => service.PrintAsync(PrintRequest.FromFile(path)));
            Assert.Equal(PrinterFailureReason.PrinterNotFound, none.Reason);

            service.Default = true;
            service.Paper = OfficePageSizes.Letter;
            PrintResult result = await service.PrintAsync(PrintRequest.FromFile(path));

            Assert.Equal("other", result.Submission.PrinterName);
            Assert.Equal(Path.GetFileName(path), service.Submitted!.DocumentName);
            Assert.Equal(612, service.Job!.Plan.Sheets[0].PaperSize.Width.ToPoints(), 1);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public async Task AnXpsDocumentPrintsItsPages() {
        using var xps = new MemoryStream();
        var document = Xps.XpsDocument.Create();
        document.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(480), global::OfficeIMO.OfficeLength.Pixels(960))).AddPath("M 0,0 L 480,0 480,960 0,960 Z", OfficeColor.Red);
        document.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(960), global::OfficeIMO.OfficeLength.Pixels(480))).AddPath("M 0,0 L 960,0 960,480 0,480 Z", OfficeColor.Blue);
        document.Save(xps);
        xps.Position = 0;
        PreparedPrint prepared = await new QueueService().PrepareAsync(PrintRequest.FromStream(xps, "queue"));
        Assert.Equal(2, prepared.Job.Plan.Sheets.Count);
        // Each sheet turns to its own page: the first is portrait and the second landscape.
        Assert.Equal([0.5, 2], prepared.Job.Plan.Sheets.Select(sheet => Math.Round(sheet.Placements[0].Width / sheet.Placements[0].Height, 2)));
        Assert.True(prepared.Job.Plan.Sheets[1].PaperSize.Width > prepared.Job.Plan.Sheets[1].PaperSize.Height);
        OfficeRasterImage first = PdfPrintJobTests.Decode(prepared.Job.RenderSheet(1, 72));
        Assert.Equal(OfficeColor.Red, first.GetPixel(first.Width / 2, first.Height / 2));
    }

    [Fact]
    public async Task ReceiptKeepsTheSubmittingQueueAndJobEvenWhenTheDefaultDiffers() {
        var service = new QueueService();
        Assert.Null(await service.GetDefaultPrinterAsync());
        service.Default = true;
        Assert.Equal("other", (await service.GetDefaultPrinterAsync())!.Name);
        var receipt = new PrintSubmission("queue", "42", 1, 1, null);
        var expected = new PrintJobStatus("queue", "42", PrintJobState.Completed);
        Assert.Equal(expected, await service.GetJobAsync(receipt));
        Assert.Equal(expected, await service.WaitForJobAsync(receipt, TimeSpan.FromSeconds(5)));
        var changes = new List<PrintJobStatus>();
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
        public OfficePageSize? Paper { get; set; }
        public PrintJob? Job { get; private set; }
        public PrintDeliveryOptions? Submitted { get; private set; }
        public Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyList<PrinterInfo>>([new("queue", false, false), new("other", Default, false)]);
        public Task<PrintJobStatus> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintJobStatus(printerName, jobId, PrintJobState.Completed));
        public Task<PrintJobStatus> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintJobStatus(printerName, jobId, PrintJobState.Canceled));
        public Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrinterStatus(printerName, PrinterState.Idle));
        public Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrinterCapabilities { PrinterName = printerName, DefaultMedia = Paper is null ? null : new PrinterMedia("default", "Default", Paper) });
        public Task<PrintPreflight> PreflightAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) {
            (Job, Submitted) = (job, options);
            return Task.FromResult(new PrintSubmission(options.PrinterName!, "1", job.Plan.Sheets.Count, options.Copies, null));
        }
    }
}
