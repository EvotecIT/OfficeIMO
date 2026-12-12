using System.Diagnostics;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Workflows.Tests;

/// <summary>
/// Qualifies the IPP client against CUPS's independent IPP Everywhere reference printer, started on a
/// loopback port with a private spool directory. Skipped where ippeveprinter is not installed.
/// </summary>
public sealed class IppEvePrinterTests {
    private const string IppEvePrinterPath = ExternalTool.IppEvePrinter;
    private static readonly TimeSpan JobTimeout = TimeSpan.FromSeconds(60);
    private static readonly byte[] Pdf = Encoding.ASCII.GetBytes(
        "%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n" +
        "3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF\n");

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task ReadsTheReferencePrinterCapabilities() {
        using var printer = EvePrinter.Start("-2", "-f", "application/pdf,image/pwg-raster");
        using var client = new IppPrintClient(printer.Uri);

        IppPrinterCapabilities capabilities = await client.GetCapabilitiesAsync();

        Assert.Equal(IppPrinterState.Idle, capabilities.State);
        Assert.False(string.IsNullOrEmpty(capabilities.MakeAndModel));
        Assert.Contains("application/pdf", capabilities.DocumentFormats);
        Assert.Contains("image/pwg-raster", capabilities.DocumentFormats);
        Assert.Equal(new[] { "one-sided", "two-sided-long-edge", "two-sided-short-edge" }, capabilities.Sides);
        Assert.Contains("iso_a4_210x297mm", capabilities.Media);
        Assert.NotNull(capabilities.MediaDefault);
        Assert.Contains(capabilities.MediaSizes, media => media.Width == 21000 && media.Height == 29700);
        Assert.NotNull(capabilities.MediaColDefault);
        Assert.NotEmpty(capabilities.ColorModes);
        Assert.NotEmpty(capabilities.Resolutions);
        Assert.Contains(new IppResolution(300, 300, IppResolutionUnits.DotsPerInch), capabilities.PwgRasterResolutions);
        Assert.Contains("2.0", capabilities.IppVersions);

        var check = await new PrintService().PreflightAsync(TwoPageJob(PrintColorMode.Color), new PrintDeliveryOptions {
            PrinterName = printer.Uri.AbsoluteUri, Duplex = PrintDuplex.LongEdge, RequireExactSettings = true
        });
        Assert.Equal(PrintValidation.IppValidateJob, check.Validation);
        Assert.True(check.CanSubmit);
        Assert.Equal(1, check.TotalPhysicalSheets);
        Assert.Empty(await client.GetJobsAsync(IppWhichJobs.NotCompleted));
        Assert.Empty(await client.GetJobsAsync(IppWhichJobs.Completed));
    }

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task PrintsPdfFromBytesAndUnknownLengthStreamsAndSpoolsIdenticalBytes() {
        using var printer = EvePrinter.Start("-2", "-f", "application/pdf,image/pwg-raster", "-c", "/usr/bin/true");
        using var client = new IppPrintClient(printer.Uri, new IppPrintClientOptions { RequestingUserName = "officeimo" });
        var options = new IppJobOptions { JobName = "ipp-pdf", Sides = "two-sided-long-edge", Media = "iso_a4_210x297mm", Orientation = IppOrientation.Portrait };

        Assert.Empty(await client.ValidateJobAsync("application/pdf", options));
        // The reference printer processes one job at a time, so each submission waits for the previous job.
        var submissions = new List<IppSubmission>();
        foreach (Stream document in new Stream[] { new MemoryStream(Pdf), new UnknownLengthStream(Pdf) }) {
            IppSubmission submission = await client.PrintAsync(document, "application/pdf", options);
            Assert.Empty(submission.UnsupportedAttributes);
            IppJobInfo finished = await client.WaitForJobAsync(submission.Job.Id, JobTimeout, TimeSpan.FromMilliseconds(100));
            Assert.Equal(IppJobState.Completed, finished.State);
            Assert.Equal(Pdf, File.ReadAllBytes(printer.SpooledDocument(submission.Job.Id, ".pdf")));
            submissions.Add(submission);
        }
        IReadOnlyList<IppJobInfo> completed = await client.GetJobsAsync(IppWhichJobs.Completed);
        Assert.Equal(submissions.Select(s => s.Job.Id), completed.Where(job => job.Name == "ipp-pdf").Select(job => job.Id).OrderBy(id => id));
    }

    [ExternalToolFact(IppEvePrinterPath, ExternalTool.IppEvePcl)]
    public async Task PrintsPwgRasterThatTheReferenceConverterProcesses() {
        // ippevepcl parses each PWG raster page; a malformed stream makes the job abort instead of complete.
        using var printer = EvePrinter.Start("-f", "image/pwg-raster", "-c", ExternalTool.Path(ExternalTool.IppEvePcl));
        using var client = new IppPrintClient(printer.Uri);
        byte[] raster = PwgRasterWriterTests.Write(
            PwgRasterWriterTests.Pattern(RasterColorSpace.Gray8, 2480 / 4, 3508 / 4, seed: 5),
            PwgRasterWriterTests.Pattern(RasterColorSpace.Rgb8, 2480 / 4, 3508 / 4, seed: 6));

        IppSubmission submission = await client.PrintAsync(raster, "image/pwg-raster", new IppJobOptions { JobName = "ipp-raster" });
        IppJobInfo finished = await client.WaitForJobAsync(submission.Job.Id, JobTimeout, TimeSpan.FromMilliseconds(100));

        Assert.Equal(IppJobState.Completed, finished.State);
        Assert.Equal(raster, File.ReadAllBytes(printer.SpooledDocument(submission.Job.Id, ".pwg")));
    }

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task ServiceTracksAndCancelsAJobThatIsStillProcessing() {
        // Without a print command the reference printer simulates several seconds of processing per job.
        using var printer = EvePrinter.Start("-f", "application/pdf");
        var service = new PrintService();
        string uri = printer.Uri.AbsoluteUri;

        PrintSubmission receipt = await service.SubmitAsync(TwoPageJob(PrintColorMode.Color), new PrintDeliveryOptions { PrinterName = uri, DocumentName = "ipp-cancel" });
        PrintJobSnapshot running = await service.GetJobAsync(uri, receipt.JobId);
        Assert.False(running.IsTerminal);
        Assert.Equal(receipt.JobId, running.JobId);
        await Assert.ThrowsAsync<TimeoutException>(() => service.WaitForJobAsync(uri, receipt.JobId, TimeSpan.FromMilliseconds(300), TimeSpan.FromMilliseconds(100)));

        PrintJobSnapshot canceled = await service.CancelJobAsync(uri, receipt.JobId);
        canceled = canceled.IsTerminal ? canceled : await service.WaitForJobAsync(uri, receipt.JobId, JobTimeout, TimeSpan.FromMilliseconds(100));
        Assert.Equal(PrintJobState.Canceled, canceled.State);
        Assert.Contains("job-canceled-by-user", canceled.StateReasons);
        // Canceling a finished job reports it instead of failing, and unknown jobs are reported as removed.
        Assert.Equal(PrintJobState.Canceled, (await service.CancelJobAsync(uri, receipt.JobId)).State);
        Assert.Equal(PrintJobState.Removed, (await service.GetJobAsync(uri, "999")).State);
        Assert.Equal(PrintJobState.Removed, (await service.CancelJobAsync(uri, "999")).State);
        await Assert.ThrowsAsync<ArgumentException>(() => service.GetJobAsync(uri, "printer-12"));
    }

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task UnsupportedFormatsAreRejectedBeforeAJobExists() {
        using var printer = EvePrinter.Start("-f", "application/pdf");
        using var client = new IppPrintClient(printer.Uri);

        IppException error = await Assert.ThrowsAsync<IppException>(() => client.PrintAsync(Pdf, "image/urf"));

        // RFC 8011 allows either status for an unsupported document-format value.
        Assert.Contains(error.StatusCode, new int?[] { 0x040A, 0x040B });
        Assert.Empty(await client.GetJobsAsync());
        IppException missing = await Assert.ThrowsAsync<IppException>(() => client.GetJobAsync(999));
        Assert.Equal(0x0406, missing.StatusCode);
    }

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task ServiceReadsCapabilitiesAndSendsVectorPdfToAPrinterThatAcceptsIt() {
        using var printer = EvePrinter.Start("-2", "-s", "10,10", "-f", "application/pdf,image/pwg-raster", "-c", "/usr/bin/true");
        var service = new PrintService();
        string uri = printer.Uri.AbsoluteUri;

        PrinterCapabilities capabilities = await service.GetCapabilitiesAsync(uri);
        Assert.Equal(uri, capabilities.PrinterName);
        Assert.Contains(capabilities.Media, media => media.Id == "iso_a4_210x297mm");
        Assert.NotNull(capabilities.DefaultMedia?.Size);
        Assert.True(capabilities.SupportsDuplex);
        Assert.True(capabilities.SupportsColor);
        Assert.Contains(capabilities.PaperSources, source => source.Id == "main");

        PrintJob job = TwoPageJob(PrintColorMode.Color);
        PrintSubmission receipt = await service.SubmitAsync(job, new PrintDeliveryOptions {
            PrinterName = uri, DocumentName = "service-pdf", Duplex = PrintDuplex.LongEdge, Copies = 2, PaperSourceId = "main"
        });

        Assert.Equal(uri, receipt.PrinterName);
        Assert.Empty(receipt.IgnoredAttributes);
        Assert.Equal(PrintJobState.Completed, (await WaitAsync(service, receipt)).State);
        using var content = new MemoryStream();
        using (Stream source = job.OpenContent()) source.CopyTo(content);
        Assert.Equal(content.ToArray(), File.ReadAllBytes(printer.SpooledDocument(Number(receipt), ".pdf")));
    }

    [ExternalToolFact(IppEvePrinterPath, ExternalTool.IppEvePcl)]
    public async Task ServiceSendsPwgRasterWithoutPdfOrMonochromeAndWhenGrayscaleIsRasterized() {
        // ippevepcl parses each PWG raster page, so the job completes only when the raster stream is well formed.
        string rasterConf = Path.Combine(Path.GetTempPath(), "officeimo-pwg-only-" + Guid.NewGuid().ToString("N") + ".conf");
        string colorConf = Path.Combine(Path.GetTempPath(), "officeimo-pdf-color-" + Guid.NewGuid().ToString("N") + ".conf");
        const string raster = "ATTR keyword pwg-raster-document-type-supported sgray_8,srgb_8\n" +
            "ATTR resolution pwg-raster-document-resolution-supported 150dpi,300dpi\n" +
            "ATTR keyword sides-supported one-sided,two-sided-long-edge,two-sided-short-edge\n";
        // An attribute file replaces the legacy flags; this printer accepts only color PWG raster and wants rotated back sides.
        File.WriteAllText(rasterConf, "ATTR mimeMediaType document-format-supported image/pwg-raster\n" + raster +
            "ATTR keyword print-color-mode-supported auto,color,monochrome\n" +
            "ATTR keyword pwg-raster-document-sheet-back rotated\n");
        // This one accepts PDF but cannot be asked to print it in monochrome.
        File.WriteAllText(colorConf, "ATTR mimeMediaType document-format-supported application/pdf,image/pwg-raster\n" + raster +
            "ATTR keyword print-color-mode-supported auto,color\n");
        try {
            string pcl = ExternalTool.Path(ExternalTool.IppEvePcl);
            using var rasterOnly = EvePrinter.Start("-a", rasterConf, "-c", pcl);
            using var colorOnly = EvePrinter.Start("-a", colorConf, "-c", pcl);
            using var monochrome = EvePrinter.Start("-f", "application/pdf,image/pwg-raster", "-c", pcl);
            var service = new PrintService();
            foreach ((EvePrinter printer, PrintColorMode color, bool rasterize) in new[] {
                (rasterOnly, PrintColorMode.Color, false), (colorOnly, PrintColorMode.Grayscale, false), (monochrome, PrintColorMode.Grayscale, true)
            }) {
                PrintSubmission receipt = await service.SubmitAsync(TwoPageJob(color), new PrintDeliveryOptions {
                    PrinterName = printer.Uri.AbsoluteUri, DocumentName = "service-raster", Duplex = PrintDuplex.LongEdge, MaximumRasterDpi = 150,
                    RasterizeGrayscale = rasterize
                });
                Assert.Equal(PrintJobState.Completed, (await WaitAsync(service, receipt)).State);
                byte[] spooled = File.ReadAllBytes(printer.SpooledDocument(Number(receipt), ".pwg"));
                Assert.Equal("RaS2", Encoding.ASCII.GetString(spooled, 0, 4));
            }
        } finally {
            File.Delete(rasterConf);
            File.Delete(colorConf);
        }
    }

    [ExternalToolFact(IppEvePrinterPath, "/bin/sh")]
    public async Task ServiceSendsGrayscaleJobsAsVectorPdfToAColorPrinterThatPrintsMonochrome() {
        using var printer = EvePrinter.StartRecordingColorMode("-s", "10,10", "-f", "application/pdf,image/pwg-raster");
        var service = new PrintService();
        PrintJob job = TwoPageJob(PrintColorMode.Grayscale);

        PrintSubmission receipt = await service.SubmitAsync(job, new PrintDeliveryOptions { PrinterName = printer.Uri.AbsoluteUri, DocumentName = "service-gray" });

        Assert.True((await service.GetCapabilitiesAsync(printer.Uri.AbsoluteUri)).SupportsColor);
        Assert.Equal(PrintJobState.Completed, (await WaitAsync(service, receipt)).State);
        using var content = new MemoryStream();
        using (Stream source = job.OpenContent()) source.CopyTo(content);
        Assert.Equal(content.ToArray(), File.ReadAllBytes(printer.SpooledDocument(Number(receipt), ".pdf")));
        Assert.Equal("monochrome", printer.RecordedColorMode(Number(receipt)));
    }

    [ExternalToolFact(IppEvePrinterPath, ExternalTool.IppEvePcl)]
    public async Task ServiceSendsAppleRasterToAPrinterThatAcceptsNoPwgRaster() {
        // With image/urf in its formats the reference printer advertises urf-supported; ippevepcl parses every URF page.
        // It drops pclm-* attributes from attribute files, so PCLm delivery is covered by the plan tests and the PCLm writer tests.
        using var urf = EvePrinter.Start("-f", "image/urf", "-c", ExternalTool.Path(ExternalTool.IppEvePcl));
        var service = new PrintService();

        Assert.Contains("image/urf", (await service.GetCapabilitiesAsync(urf.Uri.AbsoluteUri)).DocumentFormats);
        PrintSubmission receipt = await service.SubmitAsync(TwoPageJob(PrintColorMode.Color), new PrintDeliveryOptions {
            PrinterName = urf.Uri.AbsoluteUri, DocumentName = "service-urf", Duplex = PrintDuplex.LongEdge, MaximumRasterDpi = 150
        });
        Assert.Equal(PrintJobState.Completed, (await WaitAsync(service, receipt)).State);
        Assert.Equal("UNIRAST\0", Encoding.ASCII.GetString(File.ReadAllBytes(urf.SpooledDocument(Number(receipt), ".urf")), 0, 8));
    }

    [ExternalToolFact(IppEvePrinterPath, "/bin/sh")]
    public async Task ServiceMapsFinishingsQualityMediaTypeAndBorderlessToJobAttributes() {
        string conf = Path.Combine(Path.GetTempPath(), "officeimo-options-" + Guid.NewGuid().ToString("N") + ".conf");
        File.WriteAllText(conf, "ATTR mimeMediaType document-format-supported application/pdf\n" +
            "ATTR enum finishings-supported 3,4,20,93\n" +
            "ATTR enum print-quality-supported 3,4,5\n" +
            "ATTR keyword media-type-supported stationery,photographic-glossy\n" +
            "ATTR keyword media-source-supported main,manual\n" +
            "ATTR integer media-bottom-margin-supported 0,423\n" +
            "ATTR integer media-left-margin-supported 0,423\n" +
            "ATTR integer media-right-margin-supported 0,423\n" +
            "ATTR integer media-top-margin-supported 0,423\n" +
            // An attribute file replaces the built-in media lists, so it names the A4 sheet the job uses.
            "ATTR keyword media-supported iso_a4_210x297mm\n" +
            "ATTR keyword media-default iso_a4_210x297mm\n" +
            "ATTR collection media-size-supported { MEMBER integer x-dimension 21000 MEMBER integer y-dimension 29700 }\n");
        try {
            using var printer = EvePrinter.StartRecordingColorMode("-a", conf);
            var service = new PrintService();
            string uri = printer.Uri.AbsoluteUri;

            PrinterCapabilities capabilities = await service.GetCapabilitiesAsync(uri);
            Assert.Equal(new[] { PrintFinishing.Staple, PrintFinishing.StapleTopLeft, PrintFinishing.FoldHalf }, capabilities.Finishings);
            Assert.Equal(new[] { PrintQuality.Draft, PrintQuality.Normal, PrintQuality.High }, capabilities.Qualities);
            Assert.Equal(new[] { "stationery", "photographic-glossy" }, capabilities.MediaTypes.Select(type => type.Id));
            Assert.True(capabilities.SupportsBorderless);

            var options = new PrintDeliveryOptions {
                PrinterName = uri, DocumentName = "service-options", Finishings = { PrintFinishing.StapleTopLeft }, Quality = PrintQuality.High,
                MediaTypeId = "photographic-glossy", PaperSourceId = "manual", Borderless = true
            };
            PrintSubmission receipt = await service.SubmitAsync(TwoPageJob(PrintColorMode.Color), options);
            Assert.Empty(receipt.IgnoredAttributes);
            Assert.Equal(PrintJobState.Completed, (await WaitAsync(service, receipt)).State);
            IReadOnlyDictionary<string, string> job = printer.RecordedAttributes(Number(receipt));
            Assert.Equal("staple-top-left", job["IPP_FINISHINGS"]);
            Assert.Equal("high", job["IPP_PRINT_QUALITY"]);
            Assert.Contains("media-type=photographic-glossy", job["IPP_MEDIA_COL"]);
            Assert.Contains("media-source=manual", job["IPP_MEDIA_COL"]);
            Assert.Contains("media-top-margin=0", job["IPP_MEDIA_COL"]);

            // Options the printer does not list are refused before anything is sent.
            NotSupportedException punch = await Assert.ThrowsAsync<NotSupportedException>(() => service.SubmitAsync(TwoPageJob(PrintColorMode.Color),
                new PrintDeliveryOptions { PrinterName = uri, Finishings = { PrintFinishing.Punch } }));
            Assert.Contains("Staple", punch.Message);
            await Assert.ThrowsAsync<ArgumentException>(() => service.SubmitAsync(TwoPageJob(PrintColorMode.Color),
                new PrintDeliveryOptions { PrinterName = uri, MediaTypeId = "labels" }));
        } finally {
            File.Delete(conf);
        }
    }

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task ReportsAndWatchesPrinterAndJobStatus() {
        // Without a print command each job spends a few seconds processing, so the printer and job states change while watched.
        using var printer = EvePrinter.Start("-f", "application/pdf");
        var service = new PrintService();
        string uri = printer.Uri.AbsoluteUri;

        PrinterStatus idle = await service.GetPrinterStatusAsync(uri);
        Assert.Equal((PrinterState.Idle, true), (idle.State, idle.IsAcceptingJobs));

        PrintSubmission receipt = await service.SubmitAsync(TwoPageJob(PrintColorMode.Color), new PrintDeliveryOptions { PrinterName = uri });
        var jobs = new List<PrintJobSnapshot>();
        await foreach (PrintJobSnapshot status in service.WatchJobAsync(uri, receipt.JobId, JobTimeout, TimeSpan.FromMilliseconds(100))) jobs.Add(status);
        Assert.Equal(PrintJobState.Completed, jobs[^1].State);
        Assert.Contains(jobs, status => status.Printer?.State == PrinterState.Processing);
        // Each yielded status differs from the one before it.
        Assert.All(jobs.Zip(jobs.Skip(1)), pair => Assert.NotEqual((pair.First.State, pair.First.Printer?.State), (pair.Second.State, pair.Second.Printer?.State)));

        using var stop = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        await foreach (PrinterStatus status in service.WatchPrinterAsync(uri, TimeSpan.FromMilliseconds(100), stop.Token)) {
            Assert.Equal(PrinterState.Idle, status.State);
            break;
        }
    }

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task TrustsASelfSignedPrinterCertificateOnlyWhenPinned() {
        using var printer = EvePrinter.Start("-f", "application/pdf");
        string secure = printer.SecureUri.AbsoluteUri;

        IppException refused = await Assert.ThrowsAsync<IppException>(() => new PrintService().GetCapabilitiesAsync(secure));
        Match fingerprint = Regex.Match(refused.Message, "([0-9A-F]{2}:){31}[0-9A-F]{2}");
        Assert.True(fingerprint.Success, refused.Message);

        var pinned = new PrintService(new PrintServiceOptions { TrustedCertificateFingerprints = { fingerprint.Value } });
        Assert.Contains("application/pdf", (await pinned.GetCapabilitiesAsync(secure)).DocumentFormats);
        Assert.Equal(PrinterState.Idle, (await pinned.GetPrinterStatusAsync(secure)).State);
    }

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task CupsQueuesAreDeliveredOverIppWithLpStyleJobIdentifiers() {
        // The reference printer stands in for a scheduler queue: the CUPS route resolves "officeimo-test" to its URI.
        using var printer = EvePrinter.Start("-f", "application/pdf,image/pwg-raster", "-c", "/usr/bin/true");
        var scheduler = new CupsScheduler(new Uri(printer.Uri, "/"), null, (_, isClass) => isClass ? new Uri(printer.Uri, "/missing") : printer.Uri);

        CupsPdfPrinter.IppQueueRoute route = await CupsPdfPrinter.ResolveIppQueueAsync(scheduler, "officeimo-test", default)
            ?? throw new InvalidOperationException("The queue did not resolve over IPP.");
        using (route.Client) Assert.Contains("application/pdf", route.Printer.DocumentFormats);
        PrintSubmission receipt = await CupsPdfPrinter.SubmitAsync(scheduler, TwoPageJob(PrintColorMode.Color),
            new PrintDeliveryOptions { PrinterName = "officeimo-test", DocumentName = "cups-route" }, new PrinterCapabilityCache(), default);

        Assert.Equal("officeimo-test", receipt.PrinterName);
        Assert.Matches(@"^officeimo-test-\d+$", receipt.JobId);
        var tracked = new PrintService(scheduler);
        Assert.Equal(PrintJobState.Completed, (await WaitAsync(tracked, receipt)).State);
        Assert.True(File.Exists(printer.SpooledDocument(Number(receipt), ".pdf")));
    }

    /// <summary>
    /// Qualifies the CUPS route end to end: adds a temporary queue to the local scheduler that forwards to the reference printer, reads its
    /// state while it is still paused, then submits, tracks and cancels jobs over the scheduler socket and removes the queue. Opt in with
    /// OFFICEIMO_RUN_CUPS_QUALIFICATION=1; it needs lpadmin rights and never touches an existing queue.
    /// </summary>
    [CupsQualificationFact]
    public async Task QualifiesSubmissionStatusAndCancellationThroughALocalCupsQueue() {
        // Without a print command the reference printer spends a few seconds on each job, long enough to cancel one.
        using var printer = EvePrinter.Start("-2", "-f", "application/pdf,image/pwg-raster");
        string suffix = Guid.NewGuid().ToString("N").Substring(0, 8);
        string queue = "officeimo-qualification-" + suffix, stopped = "officeimo-qualification-stopped-" + suffix;
        // Enabling or pausing an existing queue asks for an administrator password, so one queue is created enabled and one,
        // without -E, stopped and rejecting jobs.
        RunCups("lpadmin", "-p", stopped, "-v", printer.Uri.AbsoluteUri, "-m", "everywhere");
        try {
            RunCups("lpadmin", "-p", queue, "-E", "-v", printer.Uri.AbsoluteUri, "-m", "everywhere");
            var service = new PrintService();
            PrinterStatus paused = await service.GetPrinterStatusAsync(stopped);
            Assert.Equal((PrinterState.Stopped, false), (paused.State, paused.IsAcceptingJobs));
            await Assert.ThrowsAnyAsync<Exception>(() => service.SubmitAsync(TwoPageJob(PrintColorMode.Color), new PrintDeliveryOptions { PrinterName = stopped }));

            PrinterCapabilities capabilities = await service.GetCapabilitiesAsync(queue);
            Assert.True(capabilities.SupportsDuplex);
            Assert.Contains(capabilities.Media, media => media.Id == "iso_a4_210x297mm");
            PrinterStatus idle = await service.GetPrinterStatusAsync(queue);
            Assert.Equal((PrinterState.Idle, true), (idle.State, idle.IsAcceptingJobs));

            PrintSubmission receipt = await service.SubmitAsync(TwoPageJob(PrintColorMode.Color), new PrintDeliveryOptions {
                PrinterName = queue, DocumentName = "cups-qualification", Duplex = PrintDuplex.LongEdge
            });
            Assert.Matches("^" + queue + @"-\d+$", receipt.JobId);
            var statuses = new List<PrintJobSnapshot>();
            await foreach (PrintJobSnapshot status in service.WatchJobAsync(queue, receipt.JobId, JobTimeout, TimeSpan.FromMilliseconds(200))) statuses.Add(status);
            Assert.Equal(PrintJobState.Completed, statuses[^1].State);
            Assert.Contains(statuses, status => status.Printer?.State == PrinterState.Processing);

            PrintSubmission canceledReceipt = await service.SubmitAsync(TwoPageJob(PrintColorMode.Grayscale), new PrintDeliveryOptions { PrinterName = queue });
            PrintJobSnapshot canceled = await service.CancelJobAsync(queue, canceledReceipt.JobId);
            canceled = canceled.IsTerminal ? canceled : await service.WaitForJobAsync(queue, canceledReceipt.JobId, JobTimeout, TimeSpan.FromMilliseconds(200));
            Assert.Equal(PrintJobState.Canceled, canceled.State);
        } finally {
            RunCups("lpadmin", "-x", stopped);
            if (Array.Exists(QueueNames(), name => name == queue)) RunCups("lpadmin", "-x", queue);
        }
    }

    private static string[] QueueNames() {
        var start = new ProcessStartInfo("lpstat", "-e") { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true };
        using Process process = Process.Start(start)!;
        string output = process.StandardOutput.ReadToEnd();
        process.WaitForExit();
        return output.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
    }

    private static void RunCups(string tool, params string[] arguments) {
        var start = new ProcessStartInfo(tool) { UseShellExecute = false, RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true };
        foreach (string argument in arguments) start.ArgumentList.Add(argument);
        using Process process = Process.Start(start)!;
        process.StandardInput.Close();
        Task<string> error = process.StandardError.ReadToEndAsync();
        _ = process.StandardOutput.ReadToEndAsync();
        // A tool that asks for a password waits on the terminal; stop it instead of hanging the run.
        if (!process.WaitForExit(30000)) {
            process.Kill();
            Assert.Fail($"{tool} {string.Join(" ", arguments)} did not finish; it may be asking for an administrator password.");
        }
        Assert.True(process.ExitCode == 0, $"{tool} {string.Join(" ", arguments)} failed: {error.Result}");
    }

    [Fact]
    public async Task AnUnreachableSchedulerLeavesQueuesToTheCommandLineTools() {
        var closed = new System.Net.Sockets.TcpListener(IPAddress.Loopback, 0);
        closed.Start();
        int port = ((IPEndPoint)closed.LocalEndpoint).Port;
        closed.Stop();
        var scheduler = new CupsScheduler(new Uri("ipp://localhost:" + port + "/"), null);

        Assert.Null(await CupsPdfPrinter.ResolveIppQueueAsync(scheduler, "officeimo-test", default));
        Assert.Null(await CupsPdfPrinter.ResolveIppQueueAsync(new CupsScheduler(null, null), "officeimo-test", default));
    }

    [ExternalToolFact("/private/var/run/cupsd")]
    public async Task TheLocalSchedulerAnswersOverItsDomainSocket() {
        // Read-only: lists installed queues and looks up a queue that does not exist.
        Assert.True(CupsScheduler.Local.IsAvailable);
        using IppPrintClient client = CupsScheduler.Local.CreateSchedulerClient();
        (IReadOnlyList<(string Name, bool IsClass)> queues, _) = await client.GetCupsQueuesAsync();
        Assert.DoesNotContain(queues, queue => queue.Name.Length == 0);
        Assert.Null(await CupsPdfPrinter.ResolveIppQueueAsync(CupsScheduler.Local, "officeimo-no-such-queue-" + Guid.NewGuid().ToString("N"), default));
    }

    [Theory]
    [InlineData("localhost:8631", "ipp://localhost:8631/")]
    [InlineData("127.0.0.2:8631", "ipp://127.0.0.2:8631/")]
    [InlineData("[::1]:8631", "ipp://[::1]:8631/")]
    [InlineData("[::1]", "ipp://[::1]:631/")]
    [InlineData("::1", "ipp://[::1]:631/")]
    [InlineData("localhost/version=1.1", "ipp://localhost:631/")]
    [InlineData(null, "ipp://localhost:631/")]
    public void LoopbackSchedulersKeepTheirConfiguredHostAndPort(string? server, string expected) {
        CupsScheduler scheduler = CupsScheduler.FromEnvironment(server, _ => false);
        Assert.True(scheduler.IsAvailable);
        Assert.Equal(new Uri(expected + "printers/q"), scheduler.Queue("q", isClass: false).PrinterUri);
        Assert.Equal(new Uri(expected + "printers/q"), scheduler.JobQueue("q").PrinterUri);
        Assert.Equal(new Uri("ipp://localhost/classes/a%20b"), CupsScheduler.FromEnvironment(null, path => path == "/run/cups/cups.sock").Queue("a b", isClass: true).PrinterUri);
    }

    [Theory]
    [InlineData("print.example.com", "ipp://print.example.com:631/")]
    [InlineData("print.example.com:8631", "ipp://print.example.com:8631/")]
    [InlineData("[2001:db8::1]:631", "ipp://[2001:db8::1]:631/")]
    public void ARemoteSchedulerSubmitsThroughLpAndTracksJobsOverIpp(string server, string expected) {
        // Only the addresses are built here; nothing is contacted.
        CupsScheduler scheduler = CupsScheduler.FromEnvironment(server, _ => false);
        Assert.False(scheduler.IsAvailable);
        Assert.Throws<PlatformNotSupportedException>(() => scheduler.Queue("q", isClass: false));
        IppPrinterEndpoint jobs = scheduler.JobQueue("office");
        Assert.Equal(new Uri(expected + "printers/office"), jobs.PrinterUri);
        Assert.Equal(12, jobs.ParseJobId("office-12"));
    }

    [Theory]
    [InlineData("localhost:0")]
    [InlineData("localhost:http")]
    [InlineData("[::1")]
    [InlineData("bad host")]
    public void UnusableCupsServerValuesLeaveJobsToTheCommandLineTools(string server) {
        CupsScheduler scheduler = CupsScheduler.FromEnvironment(server, _ => false);
        Assert.False(scheduler.IsAvailable);
        Assert.Throws<PlatformNotSupportedException>(() => scheduler.JobQueue("q"));
    }

    [ExternalToolFact(IppEvePrinterPath)]
    public async Task PrintsAWordDocumentByUriWithItsConversionReport() {
        using var printer = EvePrinter.Start("-f", "application/pdf,image/pwg-raster", "-c", "/usr/bin/true");
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-print-any-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string docx = Path.Combine(directory, "Letter.docx"), pdf = Path.Combine(directory, "Letter.pdf");
            using (OfficeIMO.Word.WordDocument document = OfficeIMO.Word.WordDocument.Create(docx)) {
                document.AddParagraph("Printed straight from Word");
                document.Save();
            }
            OfficeIMO.Pdf.PdfDocument.Create(builder => builder.Page(page => page.Size(OfficeIMO.Pdf.PdfPageSizes.A4))).Save(pdf);
            var service = new PrintService();

            PrintResult word = await service.PrintAsync(new PrintRequest {
                Layout = new PrintPlanRequest { InputPath = docx, PagesPerSheet = 2 }, UsePrinterPaper = true,
                Delivery = new PrintDeliveryOptions { PrinterName = printer.Uri.AbsoluteUri, DocumentName = "Letter.docx" }
            });
            PrintResult direct = await service.PrintAsync(new PrintRequest {
                Layout = new PrintPlanRequest { InputPath = pdf },
                Delivery = new PrintDeliveryOptions { PrinterName = printer.Uri.AbsoluteUri, DocumentName = "Letter.pdf" }
            });

            Assert.NotNull(word.Conversion);
            Assert.Equal(PrintContentKind.Vector, word.ContentKind);
            Assert.Null(direct.Conversion);
            foreach (PrintResult result in new[] { word, direct }) {
                Assert.Equal(PrintJobState.Completed, (await WaitAsync(service, result.Submission)).State);
                Assert.StartsWith("%PDF", Encoding.ASCII.GetString(File.ReadAllBytes(printer.SpooledDocument(Number(result.Submission), ".pdf")), 0, 4));
            }
            // The printer's default media is US Letter, so the converted document was laid out on it.
            OfficeIMO.Pdf.PdfPageLayoutInfo sheet = OfficeIMO.Pdf.PdfDocument.Load(printer.SpooledDocument(Number(word.Submission), ".pdf")).GetPrintablePageLayouts()[0];
            Assert.Equal((612, 792), (Math.Round(Math.Min(sheet.Width, sheet.Height)), Math.Round(Math.Max(sheet.Width, sheet.Height))));
            await Assert.ThrowsAsync<ArgumentException>(() => service.PrintAsync(new PrintRequest {
                Layout = new PrintPlanRequest { InputPath = docx, PdfPassword = "secret" },
                Delivery = new PrintDeliveryOptions { PrinterName = printer.Uri.AbsoluteUri }
            }));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static PrintJob TwoPageJob(PrintColorMode color) =>
        PrintJob.Create(OfficeIMO.Pdf.PdfDocument.Create(document => {
            document.Page(page => page.Size(OfficeIMO.Pdf.PdfPageSizes.A4).Background(OfficeIMO.OfficeColor.Red));
            document.Page(page => page.Size(OfficeIMO.Pdf.PdfPageSizes.A4).Background(OfficeIMO.OfficeColor.Blue));
        }), new PrintPlanRequest { InputPath = "snapshot.pdf", PaperSize = OfficeIMO.Pdf.PdfPageSizes.A4, ColorMode = color });

    private static Task<PrintJobSnapshot> WaitAsync(IPrintService service, PrintSubmission receipt) =>
        service.WaitForJobAsync(receipt.PrinterName, receipt.JobId, JobTimeout, TimeSpan.FromMilliseconds(100));

    private static int Number(PrintSubmission receipt) => int.Parse(receipt.JobId.Substring(receipt.JobId.LastIndexOf('-') + 1));

    private sealed class EvePrinter : IDisposable {
        private readonly Process _process;
        private readonly string _spool;

        private EvePrinter(Process process, string spool, int port) {
            _process = process;
            _spool = spool;
            Uri = new Uri($"ipp://localhost:{port}/ipp/print");
        }

        public Uri Uri { get; }

        public static EvePrinter Start(params string[] options) => Start(record: false, options);

        /// <summary>Starts a printer whose print command records each job's print-color-mode attribute.</summary>
        public static EvePrinter StartRecordingColorMode(params string[] options) => Start(record: true, options);

        public string RecordedColorMode(int jobId) => File.ReadAllText(Path.Combine(_spool, jobId + ".color-mode"));

        /// <summary>The job's IPP_* variables as the print command saw them, such as IPP_FINISHINGS or IPP_PRINT_QUALITY.</summary>
        public IReadOnlyDictionary<string, string> RecordedAttributes(int jobId) =>
            File.ReadAllLines(Path.Combine(_spool, jobId + ".env")).Select(line => line.Split('=', 2)).Where(pair => pair.Length == 2)
                .ToDictionary(pair => pair[0], pair => pair[1], StringComparer.Ordinal);

        /// <summary>The same printer over TLS: ippeveprinter answers ipps:// on its port with a self-signed certificate.</summary>
        public Uri SecureUri => new($"ipps://localhost:{Uri.Port}/ipp/print");

        private static EvePrinter Start(bool record, string[] options) {
            string spool = Path.Combine(Path.GetTempPath(), "officeimo-ippeve-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(spool);
            if (record) {
                // ippeveprinter passes job attributes to the command as IPP_* variables and the spooled file as its argument.
                string command = Path.Combine(spool, "record-color-mode.sh");
                File.WriteAllText(command, "#!/bin/sh\nprintf '%s' \"${IPP_PRINT_COLOR_MODE:-none}\" > \"$(dirname \"$1\")/$IPP_JOB_ID.color-mode\"\n" +
                    "env | grep '^IPP_' > \"$(dirname \"$1\")/$IPP_JOB_ID.env\"\n");
                if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(command, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
                options = options.Concat(new[] { "-c", command }).ToArray();
            }
            int port = FreePort();
            var start = new ProcessStartInfo(ExternalTool.Path(IppEvePrinterPath)) { UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true };
            // ippeveprinter keeps its self-signed TLS certificate under $HOME/.cups; a private home keeps it out of the user's profile.
            start.Environment["HOME"] = spool;
            foreach (string argument in new[] { "-p", port.ToString(), "-n", "localhost", "-r", "off", "-d", spool, "-k" }.Concat(options)) start.ArgumentList.Add(argument);
            start.ArgumentList.Add("OfficeIMO Test " + port);
            Process process = Process.Start(start)!;
            process.OutputDataReceived += (_, _) => { };
            process.ErrorDataReceived += (_, _) => { };
            process.BeginOutputReadLine();
            process.BeginErrorReadLine();
            var printer = new EvePrinter(process, spool, port);
            var clock = Stopwatch.StartNew();
            while (true) {
                try {
                    using var probe = new TcpClient();
                    probe.Connect("localhost", port);
                    return printer;
                } catch (SocketException) when (clock.Elapsed < TimeSpan.FromSeconds(15) && !process.HasExited) {
                    Thread.Sleep(100);
                } catch {
                    printer.Dispose();
                    throw;
                }
            }
        }

        public string SpooledDocument(int jobId, string extension) =>
            Directory.GetFiles(_spool, jobId + "-*" + extension).Single();

        public void Dispose() {
            try {
                if (!_process.HasExited) _process.Kill();
                _process.WaitForExit(5000);
            } catch (InvalidOperationException) {
            }
            _process.Dispose();
            try { Directory.Delete(_spool, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }

        private static int FreePort() {
            var listener = new TcpListener(IPAddress.Loopback, 0);
            listener.Start();
            int port = ((IPEndPoint)listener.LocalEndpoint).Port;
            listener.Stop();
            return port;
        }
    }

    private sealed class UnknownLengthStream : MemoryStream {
        public UnknownLengthStream(byte[] data) : base(data) { }
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => base.Position; set => throw new NotSupportedException(); }
    }
}

/// <summary>Runs only when OFFICEIMO_RUN_CUPS_QUALIFICATION=1 and the reference printer, lpadmin and a local scheduler are present.</summary>
public sealed class CupsQualificationFactAttribute : FactAttribute {
    public CupsQualificationFactAttribute() {
        if (Environment.GetEnvironmentVariable("OFFICEIMO_RUN_CUPS_QUALIFICATION") != "1") Skip = "Set OFFICEIMO_RUN_CUPS_QUALIFICATION=1 to add a temporary local CUPS queue.";
        else if (ExternalTool.Find(ExternalTool.IppEvePrinter) is null) Skip = "ippeveprinter is not installed on this host.";
        else if (!CupsScheduler.Local.IsAvailable) Skip = "No local CUPS scheduler is running.";
    }
}
