using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.Printing;
using Xunit;

namespace OfficeIMO.Workflows.Tests;

public sealed class PrintConversionTests {
    [Fact]
    public async Task FilesAndStreamsAreConvertedWhileAnOwnPdfIsPrintedAsItIs() {
        string directory = Directory.CreateTempSubdirectory("officeimo-print-").FullName;
        try {
            string docx = Path.Combine(directory, "Letter.docx"), pdf = Path.Combine(directory, "Letter.pdf");
            using (var document = Word.WordDocument.Create(docx)) {
                document.AddParagraph("From Word");
                document.Save();
            }
            PdfDocument.Create(builder => builder.Page(page => page.Size(OfficePageSizes.A4))).Save(pdf);
            var printers = new RecordingPrinters();

            PrintResult word = await printers.PrintAsync(PrintRequest.FromFile(docx).WithConversion());
            PrintResult direct = await printers.PrintAsync(PrintRequest.FromFile(pdf).WithConversion());
            PrintResult text = await printers.PrintAsync(PrintRequest.FromStream(new MemoryStream("From text"u8.ToArray())).WithConversion(sourceFormat: OfficeDocumentFormat.Text));

            Assert.NotNull(word.Conversion);
            Assert.Null(direct.Conversion);
            Assert.NotNull(text.Conversion);
            Assert.Equal(["Letter.docx", "Letter.pdf", "document"], printers.Jobs.Select(job => job.Options.DocumentName ?? "document"));
            Assert.Contains("From Word", Text(printers.Jobs[0].Job));
            Assert.Contains("From text", Text(printers.Jobs[2].Job));

            // Without a converter the printing package says what is missing.
            PrinterException refused = await Assert.ThrowsAsync<PrinterException>(() => printers.PrintAsync(PrintRequest.FromFile(docx)));
            Assert.Equal(PrinterFailureReason.UnsupportedDocument, refused.Reason);
            Assert.Contains("WithConversion", refused.Message);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task NamingTheFormatKeepsTheFilesDirectoryAndStreamsHonorTheSourceExtension() {
        string directory = Directory.CreateTempSubdirectory("officeimo-print-").FullName;
        try {
            string notes = Path.Combine(directory, "notes.txt");
            await File.WriteAllBytesAsync(Path.Combine(directory, "logo.png"), Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="));
            await File.WriteAllTextAsync(notes, "# Heading\n\n![Logo](logo.png)\n");
            var printers = new RecordingPrinters();
            var options = new OfficeConversionOptions { MarkdownPdf = new() };
            options.MarkdownPdf.PdfOptions.ResourcePolicy = new PdfResourcePolicy { AllowLocalFileAccess = true };

            await printers.PrintAsync(PrintRequest.FromFile(notes).WithConversion(options, OfficeDocumentFormat.Markdown));
            using (FileStream stream = File.OpenRead(notes))
                await printers.PrintAsync(PrintRequest.FromStream(stream).WithConversion(new OfficeConversionOptions { SourceExtension = ".md" }));

            Assert.Single(Read(printers.Jobs[0].Job).ExtractImages());
            Assert.DoesNotContain("#", Text(printers.Jobs[1].Job));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task ForwardOnlyConversionStopsAtTheFirstByteOverTheLimit() {
        using var source = new ForwardOnly(new byte[4096]);
        PrintRequest request = PrintRequest.FromStream(source).WithConversion(new OfficeConversionOptions { MaxInputBytes = 32 }, OfficeDocumentFormat.Text);
        Assert.Equal(PrinterFailureReason.UnsupportedDocument, (await Assert.ThrowsAsync<PrinterException>(() => new RecordingPrinters().PrepareAsync(request))).Reason);
        Assert.Equal(33, source.Position);
    }

    [Fact]
    public async Task DetectedStreamsUseTheLimitOfTheirOwnKind() {
        var options = new OfficeConversionOptions { SourceFormat = OfficeDocumentFormat.Text, MaxInputBytes = 32 };
        using var text = new ForwardOnly(new byte[1 << 20]);
        Assert.Equal(PrinterFailureReason.UnsupportedDocument, (await Assert.ThrowsAsync<PrinterException>(() =>
            new RecordingPrinters().PrepareAsync(PrintRequest.FromStream(text).WithConversion(options)))).Reason);
        Assert.InRange(text.Position, 33, 1024);

        using var pdf = new ForwardOnly(PdfDocument.Create(builder => builder.Page(page => page.Size(OfficePageSizes.A4))).ToBytes());
        PreparedPrint prepared = await new RecordingPrinters().PrepareAsync(PrintRequest.FromStream(pdf).WithConversion(options));
        Assert.Null(prepared.Conversion);
        Assert.Single(prepared.Job.Plan.Sheets);
    }

    [Fact]
    public async Task OpenOfficeDocumentsPrintUnsavedContentAndStayEditable() {
        using var word = Word.WordDocument.Create();
        word.AddParagraph("Word");
        using var book = Excel.ExcelDocument.Create();
        book.AddSheet("Data").Cell(1, 1).Value("Workbook");
        using var slides = PowerPoint.PowerPointDocument.Create();
        slides.AddSlide().AddTextBox("Presentation");
        Assert.Throws<NotSupportedException>(() => book.ToPrintRequest(conversion: new OfficeConversionOptions { Theme = OfficeTheme.Modern }));

        foreach ((PrintRequest request, string expected) in new[] {
            (word.ToPrintRequest(), "Word"), (book.ToPrintRequest(), "Workbook"), (slides.ToPrintRequest(), "Presentation")
        }) {
            PreparedPrint prepared = await new RecordingPrinters().PrepareAsync(request);
            Assert.NotNull(prepared.Conversion);
            Assert.Single(prepared.Job.Plan.Sheets);
            Assert.Contains(expected, Text(prepared.Job));
        }
        word.AddParagraph("More");
        book.AddSheet("Another");
        slides.AddSlide();
    }

    private static string Text(PrintJob job) => Read(job).ExtractText();

    private static PdfReadDocument Read(PrintJob job) {
        using Stream source = job.OpenContent();
        using var content = new MemoryStream();
        source.CopyTo(content);
        return PdfReadDocument.Open(content.ToArray());
    }

    private sealed class ForwardOnly(byte[] data) : MemoryStream(data) {
        public override bool CanSeek => false;
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    }

    /// <summary>A default queue that keeps the jobs it is given and prints nothing.</summary>
    private sealed class RecordingPrinters : IPrintService {
        public List<(PrintJob Job, PrintDeliveryOptions Options)> Jobs { get; } = [];
        public Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyList<PrinterInfo>>([new("Office", true, false)]);
        public Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrinterCapabilities { PrinterName = printerName });
        public Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) {
            Jobs.Add((job, options));
            return Task.FromResult(new PrintSubmission(options.PrinterName!, "1", job.Plan.Sheets.Count, options.Copies, null));
        }
        public Task<PrintPreflight> PreflightAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrintJobStatus> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrintJobStatus> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) => throw new NotSupportedException();
    }
}
