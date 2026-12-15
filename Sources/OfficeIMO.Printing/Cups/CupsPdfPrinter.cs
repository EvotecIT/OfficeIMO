using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

internal static partial class CupsPdfPrinter {
    internal static async Task<PrinterCapabilities> GetCapabilitiesAsync(CupsScheduler scheduler, string printerName, PrinterCapabilityCache cache, CancellationToken token) {
        IppQueueRoute? route = await ResolveIppQueueAsync(scheduler, printerName, token).ConfigureAwait(false);
        if (route is not null) {
            cache.Set(printerName, new CachedIppQueue(route.Endpoint, route.Printer));
            using (route.Client) return IppPdfPrinter.MapCapabilities(printerName, route.Printer);
        }
        await RequireDestinationAsync(scheduler, printerName, token).ConfigureAwait(false);
        PrinterCapabilities capabilities = await ReadCapabilitiesAsync(printerName, token).ConfigureAwait(false);
        cache.Set(printerName, capabilities);
        return capabilities;
    }

    /// <summary>Checks that the command-line tools may be used and know the destination.</summary>
    private static async Task RequireDestinationAsync(CupsScheduler scheduler, string printerName, CancellationToken token) {
        scheduler.RequireToolsAllowed($"The printer '{printerName}'");
        if (!(await GetPrintersAsync(scheduler, token).ConfigureAwait(false)).Any(printer => printer.Name == printerName)) throw PrinterException.NotFound(printerName);
    }

    /// <summary>Reads a job from the scheduler over IPP. Jobs submitted through lp are tracked the same way.</summary>
    internal static Task<PrintJobStatus> GetJobAsync(CupsScheduler scheduler, string printerName, string jobId, CancellationToken token) =>
        IppPdfPrinter.GetJobAsync(scheduler.JobQueue(printerName), jobId, token);

    /// <summary>Reads the queue's state from the scheduler over IPP, as a printer and then as a class.</summary>
    internal static async Task<PrinterStatus> GetPrinterStatusAsync(CupsScheduler scheduler, string printerName, CancellationToken token) {
        try {
            return await IppPdfPrinter.GetPrinterStatusAsync(scheduler.JobQueue(printerName), token).ConfigureAwait(false);
        } catch (IppException error) when (error.StatusCode == NotFound && scheduler.IsAvailable) {
            return await IppPdfPrinter.GetPrinterStatusAsync(scheduler.Queue(printerName, isClass: true), token).ConfigureAwait(false);
        }
    }

    internal static Task<PrintJobStatus> CancelJobAsync(CupsScheduler scheduler, string printerName, string jobId, CancellationToken token) =>
        IppPdfPrinter.CancelJobAsync(scheduler.JobQueue(printerName), jobId, token);

    /// <summary>A queue the scheduler answered for over IPP, with the client that reached it.</summary>
    internal sealed record IppQueueRoute(IppPrinterEndpoint Endpoint, IppPrintClient Client, IppPrinterCapabilities Printer);

    /// <summary>A queue recently reached over IPP and the attributes it reported.</summary>
    internal sealed record CachedIppQueue(IppPrinterEndpoint Endpoint, IppPrinterCapabilities Printer);

    /// <summary>
    /// Reads the queue's attributes from the scheduler over IPP. Returns null, so the command-line tools are used, when the scheduler
    /// cannot be reached over IPP or does not host the queue (a discovered destination is created by lp on first use).
    /// </summary>
    internal static async Task<IppQueueRoute?> ResolveIppQueueAsync(CupsScheduler scheduler, string queue, CancellationToken token) {
        if (!scheduler.IsAvailable) return null;
        foreach (bool isClass in new[] { false, true }) {
            IppPrinterEndpoint endpoint = scheduler.Queue(queue, isClass);
            IppPrintClient client = endpoint.CreateClient();
            try {
                return new IppQueueRoute(endpoint, client, await client.GetCapabilitiesAsync(token).ConfigureAwait(false));
            } catch (IppException error) when (error.StatusCode == NotFound) {
                client.Dispose();
            } catch (IppException error) when (error.StatusCode is null) {
                client.Dispose();
                return null;
            } catch {
                client.Dispose();
                throw;
            }
        }
        return null;
    }

    private const int NotFound = 0x0406;

    private static async Task<PrinterCapabilities> ReadCapabilitiesAsync(string printerName, CancellationToken token) {
        var choices = await RunAsync("lpoptions", ["-p", printerName, "-l"], token).ConfigureAwait(false);
        if (choices.ExitCode != 0) throw new IOException(choices.Error.Trim());
        var destination = await RunAsync("lpoptions", ["-p", printerName], token).ConfigureAwait(false);
        if (destination.ExitCode != 0) throw new IOException(destination.Error.Trim());
        return ParseCapabilities(printerName, choices.Output, destination.Output);
    }

    /// <summary>Lists the scheduler's queues over IPP together with the destinations <c>lpstat -e</c> reports, which include discovered printers.</summary>
    internal static async Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CupsScheduler scheduler, CancellationToken token) {
        IReadOnlyList<(string Name, bool IsClass)> installed = [];
        string? defaultName = null;
        bool reached = false;
        if (scheduler.IsAvailable) {
            try {
                using IppPrintClient client = scheduler.CreateSchedulerClient();
                (installed, defaultName) = await client.GetCupsQueuesAsync(token).ConfigureAwait(false);
                reached = true;
            } catch (IppException) when (scheduler.AllowsTools) {
                // Not reachable over IPP, or not a CUPS scheduler; the command-line tools still list destinations.
            }
        }
        if (reached && !scheduler.AllowsTools) return MergePrinters(installed.Select(queue => queue.Name), defaultName);
        scheduler.RequireToolsAllowed("The CUPS scheduler");
        if (!File.Exists("/usr/bin/lpstat")) {
            if (!reached) throw new PlatformNotSupportedException("Neither the CUPS scheduler nor the CUPS command-line tools are available.");
            return MergePrinters(installed.Select(queue => queue.Name), defaultName);
        }
        var queues = await RunAsync("lpstat", ["-e"], token).ConfigureAwait(false);
        if (queues.ExitCode != 0 && !reached) throw new IOException(queues.Error.Trim());
        var current = await RunAsync("lpstat", ["-d"], token).ConfigureAwait(false);
        IReadOnlyList<PrinterInfo> listed = queues.ExitCode == 0 ? ParsePrinters(queues.Output, current.Output) : [];
        return MergePrinters(installed.Select(queue => queue.Name).Concat(listed.Select(printer => printer.Name)),
            defaultName ?? listed.FirstOrDefault(printer => printer.IsDefault)?.Name);
    }

    private static IReadOnlyList<PrinterInfo> MergePrinters(IEnumerable<string> names, string? defaultName) =>
        names.Distinct(StringComparer.Ordinal).Select(name => new PrinterInfo(name, name == defaultName, false))
            .OrderByDescending(printer => printer.IsDefault).ThenBy(printer => printer.Name, StringComparer.Ordinal).ToArray();

    /// <summary>Reads <c>lpstat -e</c> and <c>lpstat -d</c>. macOS localizes the messages regardless of the locale variables, so the default is recognized by its queue name.</summary>
    internal static IReadOnlyList<PrinterInfo> ParsePrinters(string queues, string defaultDestination) {
        string[] names = queues.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(name => name.Trim()).Where(name => name.Length != 0)
            .Distinct(StringComparer.Ordinal).ToArray();
        string current = defaultDestination.Trim();
        int separator = current.LastIndexOf(": ", StringComparison.Ordinal);
        string? defaultName = separator < 0 ? null : current.Substring(separator + 2).Trim();
        return names.Select(name => new PrinterInfo(name, name == defaultName, false))
            .OrderByDescending(printer => printer.IsDefault).ThenBy(printer => printer.Name, StringComparer.Ordinal).ToArray();
    }

    /// <summary>Finds the job identifier <c>queue-number</c> in localized <c>lp</c> output.</summary>
    internal static string? ParseJobId(string output, string printerName) {
        Match receipt = Regex.Match(output, @"(?<![^\s(])" + Regex.Escape(printerName) + @"-\d+(?![^\s),.])",
            RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        return receipt.Success ? receipt.Value : null;
    }

    internal static async Task<PrintSubmission> SubmitAsync(CupsScheduler scheduler, PrintJob job, PrintDeliveryOptions options,
        PrinterCapabilityCache cache, CancellationToken token) {
        RefuseOutputFile(options);
        if (cache.TryGet(options.Printer, out CachedIppQueue cached)) {
            try {
                using IppPrintClient client = cached.Endpoint.CreateClient();
                return await IppPdfPrinter.SubmitAsync(cached.Endpoint, client, cached.Printer, job, options, token).ConfigureAwait(false);
            } catch (IppException error) when (error.StatusCode is null or NotFound) {
                // The queue stopped answering, or was removed, before the job reached it; an uncertain delivery is reported as
                // a PrinterException instead. Resolve the route again so lp is used as it would be without the cache.
                cache.Remove(options.Printer);
            }
        }
        IppQueueRoute? route = await ResolveIppQueueAsync(scheduler, options.Printer, token).ConfigureAwait(false);
        if (route is not null) {
            cache.Set(options.Printer, new CachedIppQueue(route.Endpoint, route.Printer));
            using (route.Client)
                return await IppPdfPrinter.SubmitAsync(route.Endpoint, route.Client, route.Printer, job, options, token).ConfigureAwait(false);
        }
        return await SubmitWithLpAsync(scheduler, job, options, cache, token).ConfigureAwait(false);
    }

    /// <summary>Delivers through <c>lp</c> when the scheduler cannot be reached over IPP or has not created the destination yet.</summary>
    private static async Task<PrintSubmission> SubmitWithLpAsync(CupsScheduler scheduler, PrintJob job, PrintDeliveryOptions options,
        PrinterCapabilityCache cache, CancellationToken token) {
        PrinterCapabilities capabilities = await ReadLpCapabilitiesAsync(scheduler, options, cache, token).ConfigureAwait(false);
        IgnoredPrintSettings ignored = FindIgnored(job.Plan, options, capabilities);
        // lp reports nothing back about the settings it passes on, so none of them can be confirmed.
        if (options.RequireExactSettings) throw PrinterException.Unsupported(ignored.ToList());
        // The vector content keeps source colors, so grayscale jobs send the same pixels the preview shows.
        using Stream content = job.Plan.ColorMode == PrintColorMode.Grayscale
            ? new MemoryStream(job.RasterizeToPdf(options.MaximumRasterDpi, token), writable: false)
            : job.OpenContent();
        PrintSubmission receipt = await SubmitSpoolAsync(job.Plan, options, CreateArguments(job.Plan, options, capabilities.Media, capabilities.DefaultMedia, ignored),
            content, token, RunAsync).ConfigureAwait(false);
        return receipt with {
            IgnoredSettings = ignored.ToList(),
            DeliveryFormat = job.ContentKind == PrintContentKind.Vector && job.Plan.ColorMode != PrintColorMode.Grayscale ? PrintDeliveryFormat.Pdf : PrintDeliveryFormat.Raster
        };
    }

    private static void RefuseOutputFile(PrintDeliveryOptions options) {
        if (options.OutputFilePath is not null) throw new ArgumentException("Only Windows file printers write an output file.", nameof(options));
    }

    /// <summary>Compares the request with what lp reports. The options it lists do not say whether the device supports the others, so those are left out.</summary>
    internal static IgnoredPrintSettings FindIgnored(PrintPlan plan, PrintDeliveryOptions options, PrinterCapabilities capabilities) {
        var ignored = new IgnoredPrintSettings(options, plan);
        foreach (PrintFinishing finishing in options.Finishings) ignored.Add(finishing);
        if (options.Quality != PrintQuality.PrinterDefault) ignored.Add(PrintSettingKind.Quality);
        if (options.MediaTypeId is not null) ignored.Add(PrintSettingKind.MediaType);
        if (options.Borderless) ignored.Add(PrintSettingKind.Borderless);
        if (options.Duplex is PrintDuplex.LongEdge or PrintDuplex.ShortEdge && capabilities.SupportsDuplex == false) ignored.Add(PrintSettingKind.Duplex);
        if (options.PaperSourceId is not null && !capabilities.PaperSources.Any(source => source.Id == options.PaperSourceId)) ignored.Add(PrintSettingKind.PaperSource);
        return ignored;
    }

    /// <summary>Checks a job for a destination only the command-line tools reach, without sending it.</summary>
    internal static async Task<PrintPreflight> ValidateLpAsync(CupsScheduler scheduler, PrintJob job, PrintDeliveryOptions options,
        PrinterCapabilityCache cache, CancellationToken token) {
        RefuseOutputFile(options);
        IgnoredPrintSettings ignored = FindIgnored(job.Plan, options, await ReadLpCapabilitiesAsync(scheduler, options, cache, token).ConfigureAwait(false));
        return PrintPreflight.Create(job, options, options.Printer, PrintValidation.Capabilities,
            ignored.Contains(PrintSettingKind.Duplex) ? PrintDuplex.PrinterDefault : options.Duplex, ignored.ToList());
    }

    private static async Task<PrinterCapabilities> ReadLpCapabilitiesAsync(CupsScheduler scheduler, PrintDeliveryOptions options,
        PrinterCapabilityCache cache, CancellationToken token) {
        await RequireDestinationAsync(scheduler, options.Printer, token).ConfigureAwait(false);
        if (!cache.TryGet(options.Printer, out PrinterCapabilities capabilities)) {
            capabilities = await ReadCapabilitiesAsync(options.Printer, token).ConfigureAwait(false);
            cache.Set(options.Printer, capabilities);
        }
        return capabilities;
    }

    /// <summary>Builds lp options. One media keyword applies to the whole job, so mixed-size jobs leave media selection to each PDF page.</summary>
    internal static List<string> CreateArguments(PrintPlan plan, PrintDeliveryOptions options, IReadOnlyList<PrinterMedia> media, PrinterMedia? defaultMedia,
        IgnoredPrintSettings? ignored = null) {
        var arguments = new List<string> {
            "-d", options.Printer, "-n", options.Copies.ToString(CultureInfo.InvariantCulture), "-t", options.JobName,
            "-o", "print-scaling=none", "-o", "number-up=1", "-o", "Collate=True"
        };
        OfficePageSize first = plan.Sheets[0].PaperSize;
        if (plan.Sheets.All(sheet => PdfPrinterMediaNames.SameSize(sheet.PaperSize, first))) {
            string keyword = PdfPrinterMediaNames.Match(media, defaultMedia, first)?.Id ?? PdfPrinterMediaNames.TryGetKeyword(first) ?? CustomMedia(first);
            arguments.Add("-o"); arguments.Add("media=" + keyword);
        }
        // Each composed PDF page already has its sheet's orientation. orientation-requested would ask CUPS to rotate it again.
        if (options.Duplex != PrintDuplex.PrinterDefault && ignored?.Contains(PrintSettingKind.Duplex) != true) {
            arguments.Add("-o");
            arguments.Add("sides=" + (options.Duplex == PrintDuplex.SingleSided ? "one-sided" : options.Duplex == PrintDuplex.LongEdge ? "two-sided-long-edge" : "two-sided-short-edge"));
        }
        if (options.PaperSourceId is not null && ignored?.Contains(PrintSettingKind.PaperSource) != true) {
            arguments.Add("-o"); arguments.Add(options.PaperSourceId);
        }
        return arguments;
    }

    private static string CustomMedia(OfficePageSize paper) => string.Format(CultureInfo.InvariantCulture, "Custom.{0:0.###}x{1:0.###}pt",
        Math.Min(paper.Width.ToPoints(), paper.Height.ToPoints()), Math.Max(paper.Width.ToPoints(), paper.Height.ToPoints()));

    internal delegate Task<(int ExitCode, string Output, string Error)> CupsCommandRunner(
        string command, IReadOnlyList<string> arguments, CancellationToken token, Action? started);

    internal static async Task<PrintSubmission> SubmitSpoolAsync(PrintPlan plan, PrintDeliveryOptions options,
        IReadOnlyList<string> lpOptions, Stream content, CancellationToken token, CupsCommandRunner run) {
        token.ThrowIfCancellationRequested();
        string directory = OfficeIMO.Core.Internal.OfficeTemporaryDirectory.Create("officeimo-print-");
        bool submissionUncertain = false;
        string? jobId = null;
        Exception? failure = null;
        PrintSubmission? submission = null;
        try {
            string path = Path.Combine(directory, "job.pdf");
            using (FileStream spool = OfficeIMO.Core.Internal.OfficeTemporaryFile.CreateAtPath(path, 81920, FileOptions.Asynchronous)) {
                await content.CopyToAsync(spool, 81920, token).ConfigureAwait(false);
            }
            var arguments = new List<string>(lpOptions) { "--", path };
            var result = await run("lp", arguments, token, () => submissionUncertain = true).ConfigureAwait(false);
            if (result.ExitCode != 0) {
                // A missing destination is diagnosed before lp creates a job. Other exit-1
                // failures can follow an accepted upload and an unsuccessful cancellation,
                // so the exit code alone must never make retrying appear safe.
                if (result.ExitCode == 1 && (result.Output == null || string.IsNullOrWhiteSpace(result.Output)) &&
                    result.Error.Trim() is "lp: Error - The printer or class does not exist." or
                        "/usr/bin/lp: Error - The printer or class does not exist.")
                {
                    submissionUncertain = false;
                    throw PrinterException.NotFound(options.Printer);
                }
                throw new IOException((result.Error == null || string.IsNullOrWhiteSpace(result.Error))
                    ? $"The print command failed with exit code {result.ExitCode}." : result.Error.Trim());
            }
            jobId = ParseJobId(result.Output, options.Printer)
                ?? throw new IOException("The print command returned no recognizable job acknowledgement.");
            submission = new(options.Printer, jobId, plan.Sheets.Count, options.Copies, null);
        } catch (Exception error) {
            failure = error;
            if (submissionUncertain) throw PrinterException.Uncertain(jobId, error);
            throw;
        } finally {
            submission = CleanupStaging(directory, submission, failure, submissionUncertain, jobId, path => Directory.Delete(path, recursive: true));
        }
        return submission!;
    }

    internal static PrintSubmission? CleanupStaging(string directory, PrintSubmission? receipt, Exception? failure,
        bool submissionUncertain, string? jobId, Action<string> delete) {
        try { delete(directory); }
        catch (Exception cleanup) when (cleanup is IOException or UnauthorizedAccessException) {
            string message = $"Could not remove print staging at '{directory}': {cleanup.Message}";
            if (receipt is not null) return receipt with { CleanupWarning = message };
            Exception detail = new IOException(message, cleanup);
            if (failure is not null) detail = new AggregateException(failure, detail);
            if (submissionUncertain) throw PrinterException.Uncertain(jobId, detail);
            throw detail;
        }
        return receipt;
    }

    private static async Task<(int ExitCode, string Output, string Error)> RunAsync(string command, IReadOnlyList<string> arguments, CancellationToken token, Action? started = null) {
        string executable = "/usr/bin/" + command;
        if (!File.Exists(executable)) throw new PlatformNotSupportedException("CUPS command-line printing tools are not installed.");
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(token);
        timeout.CancelAfter(TimeSpan.FromSeconds(30));
        var start = new ProcessStartInfo(executable) { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true };
        start.Environment["LC_ALL"] = "C";
#if NET8_0_OR_GREATER
        foreach (string argument in arguments) start.ArgumentList.Add(argument);
#else
        start.Arguments = string.Join(" ", arguments.Select(QuoteProcessArgument));
#endif
        using var process = new Process { StartInfo = start };
        timeout.Token.ThrowIfCancellationRequested();
        if (!process.Start()) throw new IOException("The print command could not start.");
        started?.Invoke();
        Task<string> output = ReadBoundedAsync(process.StandardOutput, timeout.Token);
        Task<string> error = ReadBoundedAsync(process.StandardError, timeout.Token);
        try {
            await WaitForExitAsync(process, timeout.Token).ConfigureAwait(false);
            return (process.ExitCode, await output.ConfigureAwait(false), await error.ConfigureAwait(false));
        } catch {
            try {
                if (!process.HasExited) {
#if NET8_0_OR_GREATER
                    process.Kill(entireProcessTree: true);
#else
                    process.Kill();
#endif
                }
            } catch (InvalidOperationException) { }
            await WaitForExitAsync(process, CancellationToken.None).ConfigureAwait(false);
            try { await Task.WhenAll(output, error).ConfigureAwait(false); }
            catch (Exception readError) when (readError is IOException or OperationCanceledException) { }
            throw;
        }
    }

    private static async Task<string> ReadBoundedAsync(StreamReader reader, CancellationToken token) {
        var text = new StringBuilder();
        char[] buffer = new char[4096];
        bool exceeded = false;
        int read;
        while ((read = await ReadAsync(reader, buffer, token).ConfigureAwait(false)) != 0) {
            int keep = Math.Min(read, 32768 - text.Length);
            text.Append(buffer, 0, keep);
            exceeded |= keep < read;
        }
        if (exceeded) throw new IOException("The print command exceeded its output limit.");
        return text.ToString();
    }
    private static async Task WaitForExitAsync(Process process, CancellationToken token) {
#if NET8_0_OR_GREATER
        await process.WaitForExitAsync(token).ConfigureAwait(false);
#else
        while (!process.HasExited) await Task.Delay(25, token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
#endif
    }

    private static async Task<int> ReadAsync(StreamReader reader, char[] buffer, CancellationToken token) {
#if NET8_0_OR_GREATER
        return await reader.ReadAsync(buffer.AsMemory(), token).ConfigureAwait(false);
#else
        token.ThrowIfCancellationRequested();
        int count = await reader.ReadAsync(buffer, 0, buffer.Length).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        return count;
#endif
    }

#if !NET8_0_OR_GREATER
    private static string QuoteProcessArgument(string value) {
        var result = new StringBuilder("\"");
        int slashes = 0;
        foreach (char character in value) {
            if (character == '\\') { slashes++; continue; }
            result.Append('\\', character == '"' ? slashes * 2 + 1 : slashes);
            result.Append(character);
            slashes = 0;
        }
        result.Append('\\', slashes * 2);
        return result.Append('"').ToString();
    }
#endif
}
