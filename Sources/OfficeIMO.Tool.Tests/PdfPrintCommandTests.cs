using System.Text.Json;
using OfficeIMO.Pdf;
using OfficeIMO.Tool.Commands.Workflow;
using OfficeIMO.Printing;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class PdfPrintCommandTests {
    [Fact]
    public async Task DirectQueueProbingRequiresAnExplicitChoice() {
        string path = Path.Combine(Path.GetTempPath(), "print-route-" + Guid.NewGuid().ToString("N") + ".pdf");
        PdfPlainTextConverter.ToPdfDocumentResult("Direct route").TrySaveWithEvidence(path).RequireSuccess();
        try {
            var service = new PrinterBoundary();
            using var output = new StringWriter();
            using var error = new StringWriter();
            int code = await WorkflowPrintCommand.RunAsync(["print", path, "--printer", "Test queue", "--prefer-direct"], output, error, default, service);
            Assert.Equal(0, code);
            Assert.True(service.Options!.PreferDirectDelivery);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public async Task PrintSendsTheComposedJobAndExplicitDeliverySettings() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-print-cli-" + Guid.NewGuid().ToString("N") + ".pdf");
        PdfPlainTextConverter.ToPdfDocumentResult("Print command content").TrySaveWithEvidence(path).RequireSuccess();
        try {
            var service = new PrinterBoundary();
            using var output = new StringWriter();
            using var error = new StringWriter();
            int checkedCode = await WorkflowPrintCommand.RunAsync(["print", path, "--printer", "Test queue", "--preflight"], output, error, default, service);
            Assert.Equal(0, checkedCode);
            Assert.Null(service.Document);
            using (var preflight = JsonDocument.Parse(output.ToString())) {
                Assert.Equal(1, preflight.RootElement.GetProperty("printedSides").GetInt32());
                Assert.Equal("Capabilities", preflight.RootElement.GetProperty("validation").GetString());
                Assert.Equal(JsonValueKind.Null, preflight.RootElement.GetProperty("physicalSheets").ValueKind);
                Assert.Equal(JsonValueKind.Null, preflight.RootElement.GetProperty("printableAreaPoints").ValueKind);
                JsonElement setting = Assert.Single(preflight.RootElement.GetProperty("settings").EnumerateArray().ToArray());
                Assert.Equal(("paper-source", true), (setting.GetProperty("setting").GetString(), setting.GetProperty("ignored").GetBoolean()));
            }
            output.GetStringBuilder().Clear();
            int code = await WorkflowPrintCommand.RunAsync(["print", path, "--printer", "Test queue", "--copies", "2", "--duplex", "long", "--dpi", "72",
                "--pages-per-sheet", "9", "--scale", "custom", "--custom-scale", "25", "--alignment", "bottom-right",
                "--margin-left", "24", "--color", "grayscale", "--raster-grayscale"],
                output, error, CancellationToken.None, service);
            Assert.Equal((int)OfficeImoToolExitCode.Success, code);
            Assert.Single(service.Document!.Plan.Sheets);
            Assert.Equal(PrintColorMode.Grayscale, service.Document.Plan.ColorMode);
            PrintPlacement placement = Assert.Single(service.Document.Plan.Sheets[0].Placements);
            Assert.Equal(0.25, placement.Scale);
            Assert.Equal(24, placement.SlotX);
            Assert.Equal(placement.SlotX + placement.SlotWidth - placement.Width, placement.X, 6);
            Assert.Equal(2, service.Options!.Copies);
            Assert.False(service.Options.PreferDirectDelivery);
            Assert.Equal(PrintDuplex.LongEdge, service.Options.Duplex);
            Assert.Equal(72, service.Options.MaximumRasterDpi);
            Assert.True(service.Options.RasterizeGrayscale);
            using (JsonDocument receipt = JsonDocument.Parse(output.ToString())) {
                Assert.Equal("officeimo.workflow.print.v2", receipt.RootElement.GetProperty("schema").GetString());
                Assert.Equal("test-42", receipt.RootElement.GetProperty("jobId").GetString());
                Assert.Equal(2, receipt.RootElement.GetProperty("copies").GetInt32());
            }

            output.GetStringBuilder().Clear();
            Assert.Equal((int)OfficeImoToolExitCode.Success, await WorkflowPrintCommand.RunAsync(["printers"], output, error, CancellationToken.None, service));
            using (JsonDocument queues = JsonDocument.Parse(output.ToString())) {
                Assert.Equal("officeimo.workflow.printers.v1", queues.RootElement.GetProperty("schema").GetString());
                Assert.Equal("Test queue", Assert.Single(queues.RootElement.GetProperty("printers").EnumerateArray().ToArray()).GetProperty("name").GetString());
            }

            output.GetStringBuilder().Clear();
            var described = new PrinterBoundary { DefaultMedia = new("Letter", "US Letter", OfficePageSizes.Letter) };
            Assert.Equal((int)OfficeImoToolExitCode.Success,
                await WorkflowPrintCommand.RunAsync(["printers", "--capabilities", "Test queue"], output, error, CancellationToken.None, described));
            using JsonDocument capabilities = JsonDocument.Parse(output.ToString());
            Assert.Equal("officeimo.workflow.printer-capabilities.v1", capabilities.RootElement.GetProperty("schema").GetString());
            JsonElement defaultMedia = capabilities.RootElement.GetProperty("defaultMedia");
            Assert.Equal("Letter", defaultMedia.GetProperty("id").GetString());
            Assert.Equal(792, defaultMedia.GetProperty("heightPoints").GetDouble());
            Assert.Equal(JsonValueKind.Null, capabilities.RootElement.GetProperty("supportsDuplex").ValueKind);
            await Assert.ThrowsAsync<WorkflowUsageException>(() => WorkflowPrintCommand.RunAsync(
                ["printers", "--capabilities", "Test queue", "--paper-sources", "Test queue"], TextWriter.Null, TextWriter.Null, CancellationToken.None, described));
        } finally { File.Delete(path); }
    }

    [Fact]
    public async Task PrintPassesFinishingQualityMediaTypeBorderlessAndReportsPrinterStatus() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-print-cli-" + Guid.NewGuid().ToString("N") + ".pdf");
        PdfPlainTextConverter.ToPdfDocumentResult("Finishing content").TrySaveWithEvidence(path).RequireSuccess();
        try {
            var service = new PrinterBoundary();
            Assert.Equal((int)OfficeImoToolExitCode.Success, await WorkflowPrintCommand.RunAsync(["print", path, "--printer", "Test queue", "--paper", "A4",
                "--finishing", "staple-top-left,FoldHalf", "--quality", "high", "--media-type", "photographic-glossy", "--borderless"],
                TextWriter.Null, TextWriter.Null, CancellationToken.None, service));
            Assert.Equal([PrintFinishing.StapleTopLeft, PrintFinishing.FoldHalf], service.Options!.Finishings);
            Assert.Equal((PrintQuality.High, "photographic-glossy", true),
                (service.Options.Quality, service.Options.MediaTypeId, service.Options.Borderless));
            await Assert.ThrowsAsync<WorkflowUsageException>(() => WorkflowPrintCommand.RunAsync(["print", path, "--printer", "Test queue", "--finishing", "4"],
                TextWriter.Null, TextWriter.Null, CancellationToken.None, service));

            using var output = new StringWriter();
            Assert.Equal((int)OfficeImoToolExitCode.Success,
                await WorkflowPrintCommand.RunAsync(["printers", "--status", "Test queue"], output, TextWriter.Null, CancellationToken.None, service));
            using (JsonDocument status = JsonDocument.Parse(output.ToString())) {
                Assert.Equal("officeimo.workflow.printer-status.v1", status.RootElement.GetProperty("schema").GetString());
                Assert.Equal("Stopped", status.RootElement.GetProperty("state").GetString());
                Assert.Equal("media-empty-error", Assert.Single(status.RootElement.GetProperty("stateReasons").EnumerateArray().ToArray()).GetString());
            }
            output.GetStringBuilder().Clear();
            await WorkflowPrintCommand.RunAsync(["printers", "--capabilities", "Test queue"], output, TextWriter.Null, CancellationToken.None, service);
            using (JsonDocument capabilities = JsonDocument.Parse(output.ToString())) {
                Assert.Equal(["staple-top-left"], capabilities.RootElement.GetProperty("finishings").EnumerateArray().Select(item => item.GetString()));
                Assert.Equal(["draft", "high"], capabilities.RootElement.GetProperty("qualities").EnumerateArray().Select(item => item.GetString()));
            }
        } finally { File.Delete(path); }
    }

    [Fact]
    public void ConnectionOptionsReadThePasswordFromTheEnvironmentAndCollectPinnedCertificates() {
        string variable = "OFFICEIMO_TEST_PRINTER_PASSWORD_" + Guid.NewGuid().ToString("N");
        Environment.SetEnvironmentVariable(variable, "secret");
        try {
            string[] rest = WorkflowPrintCommand.TakeConnectionOptions(["printers", "--printer-user", "alice", "--printer-password-env", variable,
                "--trust-certificate", "AA:BB", "--require-encryption", "--status", "ipps://printer/ipp/print", "--trust-certificate", "CC:DD"], out PrintServiceOptions options);
            Assert.Equal(["printers", "--status", "ipps://printer/ipp/print"], rest);
            System.Net.NetworkCredential credential = Assert.IsType<System.Net.NetworkCredential>(options.Credentials);
            Assert.Equal(("alice", "secret"), (credential.UserName, credential.Password));
            Assert.Equal(["AA:BB", "CC:DD"], options.TrustedCertificateFingerprints);
            Assert.True(options.RequireEncryption);
            Assert.False(options.AllowUnencryptedCredentials);
            Assert.Throws<WorkflowUsageException>(() => WorkflowPrintCommand.TakeConnectionOptions(["printers", "--printer-user", "alice"], out _));
            Assert.Throws<WorkflowUsageException>(() => WorkflowPrintCommand.TakeConnectionOptions(
                ["printers", "--printer-user", "alice", "--printer-password-env", variable + "_MISSING"], out _));
        } finally {
            Environment.SetEnvironmentVariable(variable, null);
        }
    }

    [Theory]
    [InlineData(null, 612, 792)]
    [InlineData("A3", 841.89, 1190.55)]
    public async Task PaperDefaultsToThePrinterMediaUnlessChosen(string? paper, double width, double height) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-print-cli-" + Guid.NewGuid().ToString("N") + ".pdf");
        PdfPlainTextConverter.ToPdfDocumentResult("Print command content").TrySaveWithEvidence(path).RequireSuccess();
        try {
            var service = new PrinterBoundary { DefaultMedia = new("Letter", "US Letter", OfficePageSizes.Letter) };
            // Without --printer the document goes to the default queue.
            string[] arguments = paper is null ? ["print", path] : ["print", path, "--printer", "Test queue", "--paper", paper];
            int code = await WorkflowPrintCommand.RunAsync(arguments, TextWriter.Null, TextWriter.Null, CancellationToken.None, service);
            Assert.Equal((int)OfficeImoToolExitCode.Success, code);
            Assert.Equal(("Test queue", Path.GetFileName(path)), (service.Options!.PrinterName, service.Options.DocumentName));
            OfficePageSize sheet = service.Document!.Plan.Sheets[0].PaperSize;
            Assert.Equal(width, sheet.Width.ToPoints(), 2);
            Assert.Equal(height, sheet.Height.ToPoints(), 2);
        } finally { File.Delete(path); }
    }

    [Theory]
    [InlineData(true, PdfStandardPermissions.Print | PdfStandardPermissions.HighQualityPrint, true)] // printing allowed, copying denied
    [InlineData(false, PdfStandardPermissions.Print | PdfStandardPermissions.HighQualityPrint, false)]
    [InlineData(true, PdfStandardPermissions.CopyContents, false)] // printing denied
    public async Task PlanAndPrintAdmitSourcePasswordsOnlyFromTheEnvironment(bool correctPassword, PdfStandardPermissions permissions, bool admitted) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-print-locked-" + Guid.NewGuid().ToString("N") + ".pdf");
        string variable = "OFFICEIMO_PRINT_TEST_" + Guid.NewGuid().ToString("N");
        // The plan output names the input file, so the password must be text no path can contain; a word such as
        // "reader" also matches a temporary folder that happens to include it.
        string userPassword = "synthetic-user-" + Guid.NewGuid().ToString("N");
        string password = correctPassword ? userPassword : "synthetic-wrong-" + Guid.NewGuid().ToString("N");
        byte[] plain = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Protected content")).ToBytes();
        File.WriteAllBytes(path, PdfDocument.Load(plain).Security.Encrypt(new(userPassword) { OwnerPassword = "synthetic-owner-" + Guid.NewGuid().ToString("N"), AllowedPermissions = permissions }).Pdf);
        Environment.SetEnvironmentVariable(variable, password);
        try {
            using var planOutput = new StringWriter();
            int planned = await WorkflowCommand.RunAsync(["print-plan", path, "--password-env", variable], planOutput, TextWriter.Null, CancellationToken.None);
            Assert.Equal(admitted, planned == (int)OfficeImoToolExitCode.Success);

            var service = new PrinterBoundary();
            int printed = await WorkflowCommand.RunAsync(["print", path, "--printer", "Test queue", "--paper", "A4", "--password-env", variable],
                TextWriter.Null, TextWriter.Null, CancellationToken.None, printerService: service);
            Assert.Equal(admitted, printed == (int)OfficeImoToolExitCode.Success);
            Assert.Equal(admitted, service.Document is not null);
            Assert.DoesNotContain(password, planOutput.ToString());
        } finally {
            Environment.SetEnvironmentVariable(variable, null);
            File.Delete(path);
        }
        Assert.Equal((int)OfficeImoToolExitCode.Usage, await WorkflowCommand.RunAsync(["print-plan", path, "--password-env", variable],
            TextWriter.Null, TextWriter.Null, CancellationToken.None));
    }

    [Fact]
    public async Task PrintConvertsOtherFormatsAndTracksJobs() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-print-cli-" + Guid.NewGuid().ToString("N") + ".md");
        File.WriteAllText(path, "# Heading\n\nPrinted from Markdown.");
        try {
            var service = new PrinterBoundary();
            using var output = new StringWriter();
            int code = await WorkflowPrintCommand.RunAsync(["print", path, "--printer", "ipp://localhost:8631/ipp/print", "--paper", "A4"],
                output, TextWriter.Null, CancellationToken.None, service);
            Assert.Equal((int)OfficeImoToolExitCode.Success, code);
            Assert.Equal("ipp://localhost:8631/ipp/print", service.Options!.PrinterName);
            Assert.NotEmpty(service.Document!.Plan.Sheets);

            using var status = new StringWriter();
            Assert.Equal((int)OfficeImoToolExitCode.Success, await WorkflowPrintCommand.RunAsync(
                ["print-job", "cancel", "--printer", "Test queue", "--job", "test-42"], status, TextWriter.Null, CancellationToken.None, service));
            using (JsonDocument canceled = JsonDocument.Parse(status.ToString())) {
                Assert.Equal("officeimo.workflow.print-job.v1", canceled.RootElement.GetProperty("schema").GetString());
                Assert.Equal("Canceled", canceled.RootElement.GetProperty("state").GetString());
                Assert.True(canceled.RootElement.GetProperty("isTerminal").GetBoolean());
            }
            status.GetStringBuilder().Clear();
            Assert.Equal((int)OfficeImoToolExitCode.Success, await WorkflowPrintCommand.RunAsync(
                ["print-job", "cancel", "--printer", "Test queue", "--job", "test-42", "--format", "text"], status, TextWriter.Null, CancellationToken.None, service));
            Assert.Equal("Job test-42 on Test queue: Canceled", status.ToString().Trim());
            await Assert.ThrowsAsync<WorkflowUsageException>(() => WorkflowPrintCommand.RunAsync(
                ["print-job", "status", "--printer", "Test queue"], TextWriter.Null, TextWriter.Null, CancellationToken.None, service));
        } finally { File.Delete(path); }
    }

    private sealed class PrinterBoundary : IPrintService {
        public Task<PrintJobStatus> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintJobStatus(printerName, jobId, PrintJobState.Completed));
        public Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrinterStatus(printerName, PrinterState.Stopped) { StateReasons = ["media-empty-error"], IsAcceptingJobs = true });
        public Task<PrintJobStatus> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintJobStatus(printerName, jobId, PrintJobState.Canceled));
        public PrinterMedia? DefaultMedia { get; init; }
        public PrintJob? Document { get; private set; }
        public PrintDeliveryOptions? Options { get; private set; }
        public Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default) =>
            Task.FromResult<IReadOnlyList<PrinterInfo>>([new("Test queue", true, false)]);
        public Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrinterCapabilities {
                PrinterName = printerName, DefaultMedia = DefaultMedia, Finishings = [PrintFinishing.StapleTopLeft], Qualities = [PrintQuality.Draft, PrintQuality.High]
            });
        public Task<PrintPreflight> PreflightAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintPreflight {
                Destination = options.PrinterName!, CanSubmit = true, PrintedSides = job.Plan.Sheets.Count,
                Settings = [new(PrintSettingKind.PaperSource, "tray-2", null, true)]
            });
        public Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) {
            Document = job; Options = options;
            return Task.FromResult(new PrintSubmission(options.PrinterName!, "test-42", job.Plan.Sheets.Count, options.Copies, null));
        }
    }
}
