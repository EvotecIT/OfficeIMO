using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Workflows;
using OfficeIMO.Studio.Infrastructure.Localization;
using OfficeIMO.Printing;

namespace OfficeIMO.Studio.Tests;

public sealed class PrintDeliveryTests {
    [Fact]
    public void PrintableAreaChecksOnlyTheVisiblePartOfAnOversizedPage() {
        using var pdf = PdfDocument.Create(d => d.Page(p => p.Size(OfficePageSizes.A4).Background(OfficeColor.Blue)));
        var plan = PrintPlan.Create(pdf, new PrintLayoutOptions {
            ScaleMode = PrintScaleMode.Custom, CustomScalePercent = 200
        });
        var sheet = Assert.Single(plan.Sheets);
        var page = Assert.Single(sheet.Placements);
        PrintArea WithMargin(double m) => new(m, m, sheet.PaperSize.Width.ToPoints() - 2 * m, sheet.PaperSize.Height.ToPoints() - 2 * m);
        Assert.True(page.X < 0);
        Assert.False(PrintPreviewViewModel.ExceedsPrintableArea(page, WithMargin(12)));
        Assert.True(PrintPreviewViewModel.ExceedsPrintableArea(page, WithMargin(24)));
    }

    [Theory]
    [InlineData("scale")]
    [InlineData("alignment")]
    [InlineData("subset")]
    [InlineData("color")]
    [InlineData("left")]
    [InlineData("top")]
    [InlineData("right")]
    [InlineData("bottom")]
    public async Task NewLayoutSettingsPreventSendingAStaleReviewedSnapshot(string change) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter();
            using var model = Create(printer, new StudioJobHistory(StudioLocalization.Current));
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            model.Pages = "1";
            model.SelectedPaper = new("Small fixture", new OfficePageSize(OfficeIMO.OfficeLength.Points(100),OfficeIMO.OfficeLength.Points(120)));
            await model.BuildPreviewCommand.ExecuteAsync(null);
            Assert.True(model.CanPrint, model.Status);
            switch (change) {
                case "scale": model.CustomScalePercent = 95; break;
                case "alignment": model.SelectedAlignment = model.AlignmentChoices.First(); break;
                case "subset": model.SelectedPageSubset = model.PageSubsetChoices.Last(); break;
                case "color": model.SelectedColor = model.ColorChoices.Last(); break;
                case "left": model.MarginLeft = 20; break;
                case "top": model.MarginTop = 20; break;
                case "right": model.MarginRight = 20; break;
                case "bottom": model.MarginBottom = 20; break;
            }
            Assert.False(model.HasPreview);
            Assert.False(model.CanPrint);
            Assert.False(model.PrintCommand.CanExecute(null));
            Assert.Null(printer.Document);
            return true;
        }, default);
    }

    [Fact]
    public async Task TrayDiscoveryRecoveryClearsOnlyItsOwnError() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter { DelayPaperSources = true };
            using var model = Create(printer, new StudioJobHistory(StudioLocalization.Current));
            model.Status = "Reviewed sheets ready";
            model.SelectedPrinter = new("Unavailable", false, false);
            printer.Sources["Unavailable"].SetException(new IOException("Driver offline"));
            await model.PaperSourceDiscovery;
            Assert.True(model.HasPaperSourceError);
            Assert.Contains("Driver offline", model.PaperSourceError);
            Assert.Equal("Reviewed sheets ready", model.Status);
            model.SelectedPrinter = new("Available", false, false);
            printer.Sources["Available"].SetResult([new("tray-2", "Lower tray")]);
            await model.PaperSourceDiscovery;
            Assert.False(model.HasPaperSourceError);
            Assert.Equal("Reviewed sheets ready", model.Status);
            Assert.Contains(model.PaperSourceChoices, choice => choice.Id == "tray-2");
            return true;
        }, default);
    }

    [Fact]
    public async Task SwitchingPrintersDiscardsLateTrayDiscoveryAndClearsSelection() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter { DelayPaperSources = true };
            using var model = Create(printer, new StudioJobHistory(StudioLocalization.Current));
            model.SelectedPrinter = new("First", false, false);
            Task first = model.PaperSourceDiscovery;
            Assert.True(model.IsDiscoveringPaperSources);
            model.SelectedPrinter = new("Second", false, false);
            model.PrintOutputPath = "previous-driver.pdf";
            Task second = model.PaperSourceDiscovery;
            printer.Sources["Second"].SetResult([new("second-tray", "Second tray")]);
            await second;
            model.SelectedPaperSource = model.PaperSourceChoices.Single(choice => choice.Id == "second-tray");
            printer.Sources["First"].SetResult([new("first-tray", "First tray")]);
            await first;
            Assert.Equal("second-tray", model.SelectedPaperSource.Id);
            Assert.DoesNotContain(model.PaperSourceChoices, choice => choice.Id == "first-tray");
            Assert.False(model.IsDiscoveringPaperSources);
            model.SelectedPrinter = new("Third", false, false);
            Assert.Empty(model.PrintOutputPath);
            Task third = model.PaperSourceDiscovery;
            Assert.Null(model.SelectedPaperSource.Id);
            model.Dispose();
            printer.Sources["Third"].SetResult([new("third-tray", "Third tray")]);
            await third;
            Assert.DoesNotContain(model.PaperSourceChoices, choice => choice.Id == "third-tray");
            Assert.False(model.CanPrint);
            return true;
        }, default);
    }

    [Fact]
    public async Task DeliversReviewedSnapshotAndInvalidatesChangedSettings() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter();
            int reads = 0;
            var history = new StudioJobHistory(StudioLocalization.Current);
            using var model = Create(printer, history, () => reads++);
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            model.Pages = "3,1";
            model.SelectedPagesPerSheet = model.PagesPerSheetChoices.Single(choice => choice.Value == 2);
            await model.BuildPreviewCommand.ExecuteAsync(null);
            Assert.True(model.CanPrint, model.Status);
            Assert.Single(model.Sheets);
            Assert.Equal(new[] { 3, 1 }, model.Sheets[0].Placements.Select(placement => placement.PageNumber));
            model.Copies = 2;
            model.SelectedPaperSource = model.PaperSourceChoices.Single(choice => choice.Id == "tray-2");
            model.SelectedDuplex = model.DuplexChoices.Single(choice => choice.Value == PrintDuplex.LongEdge);
            // The raster limit only affects delivery, so the reviewed job stays ready.
            model.PrintDpi = model.PrintDpiChoices.Min();
            Assert.True(model.CanPrint, model.Status);
            await model.PrintCommand.ExecuteAsync(null);
            Assert.Equal(1, reads);
            Assert.NotNull(printer.Document);
            Assert.Equal(new[] { 3, 1 }, printer.Document.Plan.SelectedPages);
            Assert.Equal(2, printer.Options!.Copies);
            Assert.Equal("tray-2", printer.Options.PaperSourceId);
            Assert.Equal(PrintDuplex.LongEdge, printer.Options.Duplex);
            Assert.Equal(model.PrintDpiChoices.Min(), printer.Options.MaximumRasterDpi);
            Assert.Contains("Printer accepted job test-7", model.Status);
            Assert.False(history.Entries[0].HasOutput);
            Assert.False(history.Entries[0].IsActive);
            model.SelectedPagesPerSheet = model.PagesPerSheetChoices.Single(choice => choice.Value == 1);
            Assert.False(model.HasPreview);
            Assert.False(model.CanPrint);
            return true;
        }, CancellationToken.None);
    }

    [Fact]
    public async Task RasterContentIsComposedAtTheSelectedResolutionAndRebuiltWhenItChanges() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter();
            // A print-only source cannot be imported as vector content, so the job carries raster sheets.
            var encryption = new PdfStandardEncryptionOptions("print-user") { OwnerPassword = "print-owner", AllowedPermissions = PdfStandardPermissions.Print | PdfStandardPermissions.HighQualityPrint };
            byte[] source = PdfDocument.Create(document => document.Page(page => page.Content(content =>
                content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Raster only"))))), new PdfCreateOptions().Encryption(encryption)).ToBytes();
            using var model = new PrintPreviewViewModel(_ => Task.FromResult<string?>(null), null,
                readSnapshot: (_, _) => Task.FromResult(PdfDocument.Load(new MemoryStream(source), new PdfLoadOptions { Password = "print-user" })),
                printers: printer, jobHistory: new StudioJobHistory(StudioLocalization.Current)) { InputPath = Path.Combine(Path.GetTempPath(), "print-only.pdf") };
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            model.Pages = "1";
            model.PrintDpi = model.PrintDpiChoices.Min();
            await model.BuildPreviewCommand.ExecuteAsync(null);
            Assert.True(model.CanPrint, model.Status);
            await model.PrintCommand.ExecuteAsync(null);
            PrintJob low = printer.Document!;
            Assert.Equal(PrintContentKind.Raster, low.ContentKind);

            model.PrintDpi = model.PrintDpiChoices.Max();
            Assert.False(model.HasPreview);
            Assert.False(model.CanPrint);
            await model.BuildPreviewCommand.ExecuteAsync(null);
            Assert.True(model.CanPrint, model.Status);
            await model.PrintCommand.ExecuteAsync(null);
            Assert.NotSame(low, printer.Document);
            Assert.InRange(SheetDpi(printer.Document!), model.PrintDpiChoices.Max() - 2, model.PrintDpiChoices.Max() + 2);
            Assert.InRange(SheetDpi(low), model.PrintDpiChoices.Min() - 2, model.PrintDpiChoices.Min() + 2);
            return true;
        }, CancellationToken.None);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CancellationDistinguishesQueuedFromStartedDelivery(bool started) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter { WaitForCancellation = true };
            var history = new StudioJobHistory(StudioLocalization.Current);
            using var model = Create(printer, history);
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            await model.BuildPreviewCommand.ExecuteAsync(null);
            using IDisposable? first = started ? null : await history.EnterAsync(CancellationToken.None);
            using IDisposable? second = started ? null : await history.EnterAsync(CancellationToken.None);
            Task printing = model.PrintCommand.ExecuteAsync(null);
            if (started) await printer.Started.Task.WaitAsync(TimeSpan.FromSeconds(5));
            Assert.True(model.IsBusy);
            Assert.False(model.CanPrint);
            history.Entries[0].CancelCommand.Execute(null);
            await printing.WaitAsync(TimeSpan.FromSeconds(5));
            Assert.False(model.IsBusy);
            Assert.False(history.Entries[0].IsActive);
            Assert.Equal(started ? "Check output" : "Cancelled", history.Entries[0].Status);
            Assert.Equal(started, printer.Document is not null);
            if (started) Assert.Contains("Check the printer queue", model.Status);
            return true;
        }, CancellationToken.None);
    }

    [Theory]
    [InlineData(PrintOrientation.Portrait)]
    [InlineData(PrintOrientation.Landscape)]
    public async Task LargestPaperAtHighestOfferedResolutionPreparesAndDelivers(PrintOrientation orientation) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter();
            using var model = Create(printer, new StudioJobHistory(StudioLocalization.Current));
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            model.Pages = "1";
            model.SelectedPaper = model.PaperChoices.Single(choice => choice.Name == "A3");
            model.SelectedOrientation = model.OrientationChoices.Single(choice => choice.Value == orientation);
            model.PrintDpi = model.PrintDpiChoices.Max();
            await model.BuildPreviewCommand.ExecuteAsync(null);
            Assert.True(model.CanPrint, model.Status);
            await model.PrintCommand.ExecuteAsync(null);
            Assert.NotNull(printer.Document);
            Assert.Single(printer.Document.Plan.Sheets);
            return true;
        }, CancellationToken.None);
    }

    [Fact]
    public async Task AcceptedPrintReportsSubstitutionsAndCleanupWarnings() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter { CleanupWarning = "Could not remove private print staging." };
            var history = new StudioJobHistory(StudioLocalization.Current);
            using var model = Create(printer, history);
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            await model.BuildPreviewCommand.ExecuteAsync(null);
            await model.PrintCommand.ExecuteAsync(null);
            Assert.StartsWith("Printer accepted job test-7", model.Status);
            Assert.Contains(printer.CleanupWarning, model.Status);
            Assert.Contains(StudioLocalization.Current.Get("PrintPreview.Duplex"), model.Status);
            Assert.Equal("Accepted by printer", history.Entries[0].Status);
            Assert.True(history.Entries[0].HasNotes);
            return true;
        }, default);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PrinterDiscoveryPreservesAcceptedStatusAndPreventsConcurrentSubmission(bool empty) {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter();
            using var model = Create(printer, new StudioJobHistory(StudioLocalization.Current));
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            await model.BuildPreviewCommand.ExecuteAsync(null);
            await model.PrintCommand.ExecuteAsync(null);
            string accepted = model.Status;
            printer.PrinterDiscovery = new(TaskCreationOptions.RunContinuationsAsynchronously);
            Task refresh = model.RefreshPrintersCommand.ExecuteAsync(null);
            Assert.False(model.CanPrint);
            Assert.False(model.PrintCommand.CanExecute(null));
            if (empty) printer.PrinterDiscovery.SetResult([]);
            else printer.PrinterDiscovery.SetException(new IOException("Driver offline"));
            await refresh;
            Assert.True(model.HasPrinterDiscoveryError);
            Assert.Equal(accepted, model.Status);
            printer.PrinterDiscovery = null;
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            Assert.False(model.HasPrinterDiscoveryError);
            Assert.True(model.CanPrint);
            Assert.Equal(accepted, model.Status);
            return true;
        }, default);
    }

    [Fact]
    public async Task PreviewBudgetDoesNotTruncateSubmittedJob() {
        using var session = TestAppBuilder.StartSession();
        await session.Dispatch(async () => {
            var printer = new RecordingPrinter();
            using var model = Create(printer, new StudioJobHistory(StudioLocalization.Current), pages: 101);
            await model.RefreshPrintersCommand.ExecuteAsync(null);
            await model.BuildPreviewCommand.ExecuteAsync(null);
            Assert.True(model.CanPrint, model.Status);
            Assert.Equal(2, model.Sheets.Count);
            model.SelectedDuplex = model.DuplexChoices.First(choice => choice.Value == PrintDuplex.LongEdge);
            Assert.Contains("Front", model.Sheets[0].Label);
            Assert.Contains("Back", model.Sheets[1].Label);
            model.SideNumber = 101;
            await model.ShowSideCommand.ExecuteAsync(null);
            Assert.Equal(101, Assert.Single(model.Sheets).SheetNumber);
            await model.CheckPrinterCommand.ExecuteAsync(null);
            Assert.Contains(model.SelectedPrinter!.Name, model.PrinterCheck);
            Assert.Null(printer.Document);
            model.Copies++;
            Assert.Empty(model.PrinterCheck);
            await model.PrintCommand.ExecuteAsync(null);
            Assert.Equal(101, printer.Document!.Plan.Sheets.Count);
            return true;
        }, default);
    }

    private static double SheetDpi(PrintJob job) {
        using Stream content = job.OpenContent();
        return PdfDocument.Load(content).Images.Extract().Single().Width * 72D / job.Plan.Sheets[0].PaperSize.Width.ToPoints();
    }

    private static PrintPreviewViewModel Create(RecordingPrinter printer, StudioJobHistory history, Action? read = null, int pages = 3) =>
        new(_ => Task.FromResult<string?>(null), null, readSnapshot: (_, _) => {
            read?.Invoke();
            return Task.FromResult(PdfDocument.Create(document => {
                for (int index = 1; index <= pages; index++) {
                    int number = index;
                    document.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(300)).Content(content =>
                        content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Reviewed page " + number)))));
                }
            }));
        }, printers: printer, jobHistory: history) { InputPath = Path.Combine(Path.GetTempPath(), "reviewed-snapshot.pdf") };

    private sealed class RecordingPrinter : IPrintService {
        public Task<PrintJobStatus> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintJobStatus(printerName, jobId, PrintJobState.Completed));
        public Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default) => throw new NotSupportedException();
        public Task<PrintJobStatus> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintJobStatus(printerName, jobId, PrintJobState.Canceled));
        public PrintJob? Document { get; private set; }
        public PrintDeliveryOptions? Options { get; private set; }
        public bool WaitForCancellation { get; init; }
        public string? CleanupWarning { get; init; }
        public TaskCompletionSource<IReadOnlyList<PrinterInfo>>? PrinterDiscovery { get; set; }
        public bool DelayPaperSources { get; init; }
        public Dictionary<string, TaskCompletionSource<IReadOnlyList<PrinterPaperSource>>> Sources { get; } = new();
        public TaskCompletionSource Started { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default) =>
            PrinterDiscovery?.Task ?? Task.FromResult<IReadOnlyList<PrinterInfo>>([new("Test queue", true, false)]);
        public async Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default) {
            IReadOnlyList<PrinterPaperSource> sources = [new("tray-2", "Lower tray")];
            if (DelayPaperSources) {
                var completion = new TaskCompletionSource<IReadOnlyList<PrinterPaperSource>>(TaskCreationOptions.RunContinuationsAsynchronously);
                Sources.Add(printerName, completion);
                sources = await completion.Task; // Deliberately model a driver that ignores cancellation.
            }
            return new PrinterCapabilities { PrinterName = printerName, PaperSources = sources };
        }
        public Task<PrintPreflight> PreflightAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) =>
            Task.FromResult(new PrintPreflight {
                Destination = options.PrinterName!, CanSubmit = true, Settings = [new(PrintSettingKind.Duplex, options.Duplex.ToString())]
            });
        public async Task<PrintSubmission> SubmitAsync(PrintJob document, PrintDeliveryOptions options, CancellationToken cancellationToken = default) {
            Document = document;
            Options = options;
            Started.TrySetResult();
            if (WaitForCancellation) {
                try { await Task.Delay(Timeout.Infinite, cancellationToken); }
                catch (OperationCanceledException error) { throw new PrinterException(PrinterFailureReason.DeliveryUncertain, "Check the printer queue before retrying.", error) { JobId = "test-7" }; }
            }
            return new(options.PrinterName!, "test-7", document.Plan.Sheets.Count, options.Copies, null) { CleanupWarning = CleanupWarning, IgnoredSettings = [new(PrintSettingKind.Duplex, "PrinterDefault", null, true)] };
        }
    }
}
