using System.ComponentModel;
using System.Runtime.InteropServices;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Printing.Tests;

/// <summary>
/// Runs the Windows spooler calls against the built-in Microsoft Print to PDF queue: discovery, driver capabilities,
/// DEVMODE merging, GDI delivery, printer state, and reading and deleting a job. Opt in with
/// OFFICEIMO_RUN_WINDOWS_PRINT_QUALIFICATION=1; it changes no queue settings and writes only under the test's temporary folder.
/// </summary>
[System.Runtime.Versioning.SupportedOSPlatform("windows")]
public sealed class WindowsSpoolerQualificationTests : IDisposable {
    internal const string PdfQueue = "Microsoft Print to PDF";
    private static readonly TimeSpan JobTimeout = TimeSpan.FromSeconds(60);
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-WindowsPrint-" + Guid.NewGuid().ToString("N"));

    public WindowsSpoolerQualificationTests() => Directory.CreateDirectory(_folder);

    public void Dispose() {
        try { Directory.Delete(_folder, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
    }

    [Fact]
    public void TextRemainsVectorGeometryInTheWindowsPackage() {
        using var document = PdfDocument.Create(d => d.Page(p => p.Size(OfficePageSizes.A4)
            .Content(c => c.Item(i => i.Paragraph(text => text.AddText("Vector test 123"))))));
        var job = PrintJob.Create(document);
        var bytes = job.ComposeXps(72, default);
        Assert.NotNull(bytes);
        var page = Assert.Single(OfficeIMO.Xps.XpsDocument.Load(bytes).Pages);
        var markup = page.GetMarkup();
        // Renderers may combine a run into one path. Check for the contours of the letters.
        string contours = string.Concat(markup.Descendants().Where(e => e.Name.LocalName == "Path")
            .Select(e => (string?)e.Attribute("Data")));
        Assert.True(contours.Count(c => c is 'M' or 'm') >= 13, contours[..Math.Min(400, contours.Length)]);
        Assert.DoesNotContain(markup.Descendants(), e => e.Name.LocalName == "ImageBrush");
        Assert.Equal(OfficePageSizes.A4.Width.ToPoints(), page.Width.ToPoints(), 2);
    }

    [WindowsPrintQualificationFact]
    public async Task VectorQueueDeliversOutlinesThroughThePrintDocumentPackageTarget() {
        var service = new PrintService();
        string output = Path.Combine(_folder, "vector.pdf");
        using var document = PdfDocument.Create(d => d.Page(p => p.Size(OfficePageSizes.A4)
            .Content(c => c.Item(i => i.Paragraph(text => text.AddText("Vector test 123"))))));
        var job = PrintJob.Create(document);
        var receipt = await service.SubmitAsync(job, new PrintDeliveryOptions {
            PrinterName = PdfQueue, DocumentName = "OfficeIMO vector", OutputFilePath = output, MaximumRasterDpi = 72
        });
        Assert.Equal(PrintDeliveryFormat.Xps, receipt.DeliveryFormat);
        Assert.True(uint.TryParse(receipt.JobId, out _));
        AssertPage(Assert.Single(await ReadPagesAsync(output)), 595, 842);
        using var printed = PdfDocument.Load(output);
        Assert.Empty(printed.Images.Extract());
        Assert.True(PdfReadDocument.Open(File.ReadAllBytes(output)).Pages[0].ToDrawing().Elements.Count > 1);
    }

    [WindowsPrintQualificationFact]
    public async Task MixedVectorAndImagePagesReachTheSameQueueJob() {
        string output = Path.Combine(_folder, "mixed-vector.pdf");
        byte[] image = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC");
        var size = OfficeLength.Points(72);
        using var document = PdfDocument.Create(d => {
            d.Page(p => p.Size(OfficePageSizes.A4).Content(c => c.Item(i => i.Paragraph(text => text.AddText("Vector test 123")))));
        }).Canvas(canvas => canvas.Image(image, size, size, size, size));
        var job = PrintJob.Create(document);
        Assert.Equal(2, job.Plan.Sheets.Count);
        var receipt = await new PrintService().SubmitAsync(job, new PrintDeliveryOptions {
            PrinterName = PdfQueue, DocumentName = "OfficeIMO mixed", OutputFilePath = output, MaximumRasterDpi = 72
        });
        Assert.Equal(PrintDeliveryFormat.Xps, receipt.DeliveryFormat);
        Assert.Equal(2, (await ReadPagesAsync(output)).Count);
        using var printed = PdfDocument.Load(output);
        Assert.NotEmpty(printed.Images.Extract());
    }

    [WindowsPrintQualificationFact]
    public async Task FilePrinterIsDiscoveredWithItsDriverMediaAndState() {
        var service = new PrintService();

        PrinterInfo printer = Assert.Single(await service.GetPrintersAsync(), info => info.Name == PdfQueue);
        Assert.True(printer.RequiresOutputFile);
        PrinterCapabilities capabilities = await service.GetCapabilitiesAsync(PdfQueue);
        Assert.Contains(capabilities.Media, media => Near(media.Size, OfficePageSizes.A4));
        Assert.Contains(capabilities.Media, media => Near(media.Size, OfficePageSizes.Letter));
        Assert.Empty(capabilities.Finishings);
        Assert.NotEqual(true, capabilities.SupportsBorderless);

        PrinterStatus status = await service.GetPrinterStatusAsync(PdfQueue);
        Assert.Equal(PrinterState.Idle, status.State);
        Assert.True(status.IsAcceptingJobs);
        await foreach (PrinterStatus watched in service.WatchPrinterAsync(PdfQueue, TimeSpan.FromMilliseconds(100))) {
            Assert.Equal(PrinterState.Idle, watched.State);
            break;
        }
        await Assert.ThrowsAsync<PrinterException>(() => service.GetPrinterStatusAsync("OfficeIMO queue that does not exist " + Guid.NewGuid().ToString("N")));
    }

    [WindowsPrintQualificationFact]
    public async Task GdiDeliveryWritesEachSheetInItsOwnOrientation() {
        var service = new PrintService();
        string output = Path.Combine(_folder, "mixed.pdf");
        PrintJob job = PrintJob.Create(PdfDocument.Create(document => {
            document.Page(page => page.Size(OfficePageSizes.A4).Background(OfficeColor.Red));
            document.Page(page => page.Size(OfficePageSizes.A4.Landscape()).Background(OfficeColor.Blue));
        }));

        var options = new PrintDeliveryOptions {
            PrinterName = PdfQueue, DocumentName = "officeimo-windows-qualification", OutputFilePath = output, MaximumRasterDpi = 72
        };
        PrintPreflight check = await service.PreflightAsync(job, options);
        Assert.True(check.CanSubmit);
        Assert.Equal(PrintValidation.WindowsDriver, check.Validation);
        Assert.True(check.PrintableArea?.Width > 0);
        Assert.False(File.Exists(output));
        PrintSubmission receipt = await service.SubmitAsync(job, options);

        Assert.Equal(output, receipt.OutputFilePath);
        Assert.True(uint.TryParse(receipt.JobId, out _));
        PrintJobStatus done = await service.WaitForJobAsync(PdfQueue, receipt.JobId, JobTimeout, TimeSpan.FromMilliseconds(100));
        Assert.True(done.State is PrintJobState.Completed or PrintJobState.Removed, done.State.ToString());
        IReadOnlyList<PdfPageLayoutInfo> pages = await ReadPagesAsync(output);
        Assert.Equal(2, pages.Count);
        AssertPage(pages[0], 595, 842);
        AssertPage(pages[1], 842, 595);
    }

    [WindowsPrintQualificationFact]
    public async Task CopiesOfAJobArriveAsWholeSetsOnThePaperRequested() {
        var service = new PrintService();
        string output = Path.Combine(_folder, "copies.pdf");
        PrintJob job = PrintJob.Create(PdfDocument.Create(document => {
            document.Page(page => page.Size(OfficePageSizes.Letter).Background(OfficeColor.Green));
            document.Page(page => page.Size(OfficePageSizes.Letter).Background(OfficeColor.Blue));
        }), new PrintLayoutOptions { PaperSize = OfficePageSizes.Letter, ColorMode = PrintColorMode.Grayscale });

        PrintSubmission receipt = await service.SubmitAsync(job, new PrintDeliveryOptions {
            PrinterName = PdfQueue, OutputFilePath = output, Copies = 2, MaximumRasterDpi = 72
        });

        Assert.Equal((2, 2), (receipt.SheetCount, receipt.Copies));
        await service.WaitForJobAsync(PdfQueue, receipt.JobId, JobTimeout, TimeSpan.FromMilliseconds(100));
        IReadOnlyList<PdfPageLayoutInfo> pages = await ReadPagesAsync(output);
        Assert.Equal(4, pages.Count);
        foreach (PdfPageLayoutInfo page in pages) AssertPage(page, 612, 792);
        // Collated copies repeat the whole set: green, blue, green, blue rather than green, green, blue, blue.
        using PdfDocument printed = PdfDocument.Load(output);
        PrintJob check = PrintJob.Create(printed);
        OfficeColor[] centers = Enumerable.Range(1, 4).Select(sheet => {
            OfficeRasterImage raster = check.RenderRaster(sheet, 36, check.MaxPixelsPerImage, default).Raster;
            return raster.GetPixel(raster.Width / 2, raster.Height / 2);
        }).ToArray();
        // Each printed page must show its source page's gray, which tells green from blue in the requested order.
        byte green = OfficeColorTransforms.Grayscale(OfficeColor.Green).R, blue = OfficeColorTransforms.Grayscale(OfficeColor.Blue).R;
        byte[] expected = [green, blue, green, blue];
        for (int index = 0; index < 4; index++) {
            int other = expected[index] == green ? blue : green;
            Assert.True(Math.Abs(centers[index].R - expected[index]) < Math.Abs(centers[index].R - other), $"Page {index + 1} shows gray {centers[index].R}.");
        }
    }

    [WindowsPrintQualificationFact]
    public async Task SettingsTheDriverDoesNotKeepAreReportedOrRefusedBeforeAJobStarts() {
        var service = new PrintService();
        PrintJob job = PrintJob.Create(PdfDocument.Create(document => document.Page(page => page.Size(OfficePageSizes.A4))),
            new PrintLayoutOptions());
        string output = Path.Combine(_folder, "quality.pdf");

        // The PDF driver has no quality setting and offers no finishing or borderless printing, so nothing is spooled.
        var options = new PrintDeliveryOptions {
            PrinterName = PdfQueue, OutputFilePath = output, Quality = PrintQuality.High, Finishings = { PrintFinishing.StapleTopLeft }, Borderless = true, RequireExactSettings = true
        };
        PrinterException refused = await Assert.ThrowsAsync<PrinterException>(() => service.SubmitAsync(job, options));
        Assert.Equal(PrinterFailureReason.UnsupportedSettings, refused.Reason);
        Assert.Contains(refused.Settings, setting => setting.Kind == PrintSettingKind.Finishing);
        Assert.False(File.Exists(output));
        await Assert.ThrowsAsync<ArgumentException>(() => service.SubmitAsync(job, new PrintDeliveryOptions { PrinterName = PdfQueue }));

        // Without RequireExactSettings the job prints and its receipt lists what the driver left out.
        options.RequireExactSettings = false;
        PrintSubmission receipt = await service.SubmitAsync(job, options);
        Assert.Equal(new[] { PrintSettingKind.Borderless, PrintSettingKind.Finishing, PrintSettingKind.Quality }, receipt.IgnoredSettings.Select(setting => setting.Kind).OrderBy(kind => kind));
        await ReadPagesAsync(output);
    }

    [WindowsPrintQualificationFact]
    public async Task OpenJobIsReadAndDeletedThroughTheSpooler() {
        var service = new PrintService();
        // A document started and not yet ended stays in the queue as spooling, which gives the job calls a live job to read.
        using var open = OpenSpoolJob.Start(PdfQueue, Path.Combine(_folder, "open.prn"));
        string jobId = open.JobId.ToString(System.Globalization.CultureInfo.InvariantCulture);

        PrintJobStatus running = await service.GetJobAsync(PdfQueue, jobId);
        Assert.Equal(PrintJobState.Processing, running.State);
        Assert.Contains("spooling", running.StateReasons);

        PrintJobStatus deleted = await service.CancelJobAsync(PdfQueue, jobId);
        Assert.True(deleted.State is PrintJobState.Canceled or PrintJobState.Removed, deleted.State.ToString());
        open.End();
        PrintJobStatus gone = await service.WaitForJobAsync(PdfQueue, jobId, JobTimeout, TimeSpan.FromMilliseconds(100));
        Assert.True(gone.State is PrintJobState.Canceled or PrintJobState.Removed, gone.State.ToString());
        Assert.Equal(PrintJobState.Removed, (await service.CancelJobAsync(PdfQueue, "4294967295")).State);
        Assert.Equal(PrintJobState.Removed, (await service.GetJobAsync(PdfQueue, "4294967295")).State);
    }

    [WindowsPrintQualificationFact]
    public void PrintTicketSelectionsAreMergedIntoTheDriverSettings() {
        // The driver turns a ticket's orientation into dmOrientation, which shows the ticket reached the settings the job uses.
        byte[] landscape = WindowsPdfPrinter.ApplyTicketToDefaults(PdfQueue, [new("PageOrientation", "Landscape", PrintSettingKind.Other)]);
        byte[] portrait = WindowsPdfPrinter.ApplyTicketToDefaults(PdfQueue, [new("PageOrientation", "Portrait", PrintSettingKind.Other)]);

        Assert.Equal(2, BitConverter.ToInt16(landscape, WindowsPrinterSettings.DevModeOrientation));
        Assert.Equal(1, BitConverter.ToInt16(portrait, WindowsPrinterSettings.DevModeOrientation));
        // An option the driver does not have is dropped while merging and refused rather than printed without it.
        var dropped = Assert.Throws<InvalidOperationException>(() => WindowsPdfPrinter.ApplyTicketToDefaults(PdfQueue, [new("PageBorderless", "Borderless", PrintSettingKind.Borderless)]));
        Assert.Contains("PageBorderless", dropped.Message);
    }

    [WindowsPrintQualificationFact]
    public async Task QualitiesListedInAPrintTicketAreKeptByTheDriver() {
        // v4 drivers, such as the IPP class driver, keep print quality in the print ticket rather than dmPrintQuality.
        var service = new PrintService();
        foreach (PrinterInfo printer in await service.GetPrintersAsync()) {
            PrinterCapabilities capabilities = await service.GetCapabilitiesAsync(printer.Name);
            foreach (PrintQuality quality in capabilities.Qualities) {
                WindowsPrintTicket.Selection selection = Assert.Single(WindowsPrintTicket.Select(
                    WindowsJobSettings.Resolve(new PrintDeliveryOptions { Quality = quality }, capabilities, new PrintPlan(1, [1], [new PrintSheet(1, OfficePageSizes.A4, [])])),
                    CapabilitiesFor(quality)));
                // Throws when the driver drops the quality while merging.
                _ = WindowsPdfPrinter.ApplyTicketToDefaults(printer.Name, [selection]);
            }
        }
    }

    private static byte[] CapabilitiesFor(PrintQuality quality) => System.Text.Encoding.UTF8.GetBytes(
        "<psf:PrintCapabilities xmlns:psf=\"http://schemas.microsoft.com/windows/2003/08/printing/printschemaframework\" " +
        "xmlns:psk=\"http://schemas.microsoft.com/windows/2003/08/printing/printschemakeywords\" version=\"1\">" +
        "<psf:Feature name=\"psk:PageOutputQuality\"><psf:Option name=\"psk:" + quality + "\"/></psf:Feature></psf:PrintCapabilities>");

    private static bool Near(OfficePageSize? size, OfficePageSize expected) =>
        size is OfficePageSize actual && Math.Abs(actual.Width.ToPoints() - expected.Width.ToPoints()) < 1 && Math.Abs(actual.Height.ToPoints() - expected.Height.ToPoints()) < 1;

    private static async Task<IReadOnlyList<PdfPageLayoutInfo>> ReadPagesAsync(string path) {
        await WaitForFileAsync(path);
        using PdfDocument printed = PdfDocument.Load(path);
        return printed.GetPrintablePageLayouts();
    }

    private static void AssertPage(PdfPageLayoutInfo page, double width, double height) {
        Assert.InRange(page.Width, width - 2, width + 2);
        Assert.InRange(page.Height, height - 2, height + 2);
    }

    /// <summary>The PDF driver finishes writing the file after the spooler reports the job.</summary>
    private static async Task WaitForFileAsync(string path) {
        DateTime limit = DateTime.UtcNow + JobTimeout;
        while (DateTime.UtcNow < limit) {
            try {
                if (File.Exists(path)) {
                    using FileStream stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None);
                    if (stream.Length > 0) return;
                }
            } catch (IOException) { }
            await Task.Delay(100);
        }
        throw new TimeoutException("The PDF printer did not finish " + path + ".");
    }

    /// <summary>A raw spooler document left open, so its job stays in the queue until ended.</summary>
    private sealed class OpenSpoolJob : IDisposable {
        private IntPtr _printer;
        private bool _ended;

        private OpenSpoolJob(IntPtr printer, uint jobId) {
            _printer = printer;
            JobId = jobId;
        }

        public uint JobId { get; }

        public static OpenSpoolJob Start(string queue, string outputFile) {
            if (!OpenPrinter(queue, out IntPtr printer, IntPtr.Zero)) throw new Win32Exception();
            var info = new DocInfo1 { DocumentName = "officeimo-open-job", OutputFile = outputFile, DataType = "RAW" };
            uint job = StartDocPrinter(printer, 1, ref info);
            if (job == 0) {
                int error = Marshal.GetLastWin32Error();
                _ = ClosePrinter(printer);
                throw new Win32Exception(error);
            }
            return new OpenSpoolJob(printer, job);
        }

        public void End() {
            if (_ended) return;
            _ended = true;
            _ = EndDocPrinter(_printer);
        }

        public void Dispose() {
            if (_printer == IntPtr.Zero) return;
            End();
            _ = ClosePrinter(_printer);
            _printer = IntPtr.Zero;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct DocInfo1 {
            [MarshalAs(UnmanagedType.LPWStr)] public string DocumentName;
            [MarshalAs(UnmanagedType.LPWStr)] public string? OutputFile;
            [MarshalAs(UnmanagedType.LPWStr)] public string? DataType;
        }

        [DllImport("winspool.drv", EntryPoint = "OpenPrinterW", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool OpenPrinter(string name, out IntPtr handle, IntPtr defaults);
        [DllImport("winspool.drv", EntryPoint = "StartDocPrinterW", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint StartDocPrinter(IntPtr printer, uint level, ref DocInfo1 info);
        [DllImport("winspool.drv", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool EndDocPrinter(IntPtr printer);
        [DllImport("winspool.drv", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ClosePrinter(IntPtr printer);
    }
}

/// <summary>Runs only on Windows with OFFICEIMO_RUN_WINDOWS_PRINT_QUALIFICATION=1 and the Microsoft Print to PDF queue installed.</summary>
public sealed class WindowsPrintQualificationFactAttribute : FactAttribute {
    public WindowsPrintQualificationFactAttribute() {
        if (!OperatingSystem.IsWindows()) Skip = "The Windows spooler is only available on Windows.";
        else if (Environment.GetEnvironmentVariable("OFFICEIMO_RUN_WINDOWS_PRINT_QUALIFICATION") != "1")
            Skip = "Set OFFICEIMO_RUN_WINDOWS_PRINT_QUALIFICATION=1 to print to the Microsoft Print to PDF queue.";
        else if (!WindowsPdfPrinter.GetPrinters(CancellationToken.None).Any(printer => printer.Name == WindowsSpoolerQualificationTests.PdfQueue))
            Skip = "The Microsoft Print to PDF queue is not installed.";
    }
}
