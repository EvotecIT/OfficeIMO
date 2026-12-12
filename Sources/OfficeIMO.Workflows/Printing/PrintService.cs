using System.Net;
using OfficeIMO.Internal;
namespace OfficeIMO.Workflows;

/// <summary>An installed operating-system printer queue.</summary>
public sealed record PrinterInfo(string Name, bool IsDefault, bool RequiresOutputFile) {
    /// <inheritdoc />
    public override string ToString() => Name;
}

/// <summary>A paper source reported by a specific printer queue.</summary>
/// <param name="Id">Provider identifier, valid only for the queried queue.</param>
/// <param name="Name">Driver-supplied display name.</param>
public sealed record PrintPaperSourceInfo(string Id, string Name) {
    /// <inheritdoc />
    public override string ToString() => Name;
}

/// <summary>Driver duplex request.</summary>
public enum PrintDuplex {
    /// <summary>Keep the printer's configured duplex default.</summary>
    PrinterDefault,
    /// <summary>Print one side per sheet.</summary>
    SingleSided,
    /// <summary>Turn double-sided pages along the long edge.</summary>
    LongEdge,
    /// <summary>Turn double-sided pages along the short edge.</summary>
    ShortEdge
}

/// <summary>How a job reaches a Windows queue's printer.</summary>
public enum PrintRoute {
    /// <summary>
    /// Send the job as PDF straight to the queue's printer over IPP when it answers there, accepts jobs and lists <c>application/pdf</c>;
    /// otherwise, or when that fails before the printer accepts the job, print through the queue.
    /// </summary>
    Automatic,
    /// <summary>Always print through the Windows queue and its driver, using XPS where supported.</summary>
    Queue
}

/// <summary>Delivery options applied to a composed print job.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PrintDeliveryOptions {
    /// <summary>Installed queue name, or an <c>ipp://</c> or <c>ipps://</c> printer URI.</summary>
    public required string PrinterName { get; set; }
    /// <summary>Spooler document label.</summary>
    public string DocumentName { get; set; } = "OfficeIMO document";
    /// <summary>Number of collated copies, from 1 through 100.</summary>
    public int Copies { get; set; } = 1;
    /// <summary>Duplex request, or the driver default.</summary>
    public PrintDuplex Duplex { get; set; }
    /// <summary>Identifier returned by paper-source discovery, or null to retain the queue default.</summary>
    public string? PaperSourceId { get; set; }
    /// <summary>New local output path for a Windows file printer. Existing paths are rejected before submission.</summary>
    public string? OutputFilePath { get; set; }
    /// <summary>Highest resolution, from 72 through 600 DPI, used when a transport rasterizes sheets. Defaults to 300.</summary>
    /// <remarks>Windows rasterizes at the device resolution up to this limit. IPP printers and CUPS queues receive raster sheets for raster jobs, for grayscale jobs
    /// the printer cannot convert itself, and when the printer does not accept PDF.</remarks>
    public double MaximumRasterDpi { get; set; } = 300;
    /// <summary>Sends grayscale jobs to IPP printers and CUPS queues as gray raster sheets, so the printout matches the preview pixel for pixel.</summary>
    /// <remarks>By default a grayscale job goes to an IPP printer or CUPS queue reached over IPP that lists <c>application/pdf</c> and the <c>monochrome</c>
    /// print-color-mode, and can make the requested copies, as vector PDF with
    /// <c>print-color-mode=monochrome</c>, and the printer converts it to gray. That is much faster and keeps text sharp, but the printer's conversion can differ
    /// from the preview in light fills and in how colors map to gray. Other printers receive gray raster sheets, CUPS queues printed through <c>lp</c> receive
    /// rasterized PDF, and Windows queues receive grayscale jobs as raster sheets.</remarks>
    public bool RasterizeGrayscale { get; set; }
    /// <summary>Finishing operations, such as stapling, punching or folding. Each must be listed in <see cref="PrinterCapabilities.Finishings"/>.</summary>
    /// <remarks>IPP printers and CUPS queues reached over IPP receive them as <c>finishings</c>. Windows queues receive staple positions, saddle stitching and hole punching as print ticket features when the driver's print capabilities list them;
    /// <c>DEVMODE</c> has no finishing fields.</remarks>
    public IList<PrintFinishing> Finishings { get; set; } = new List<PrintFinishing>();
    /// <summary>Print quality, or the printer default. IPP printers must list it in <see cref="PrinterCapabilities.Qualities"/>; Windows drivers must accept it.</summary>
    public PrintQuality Quality { get; set; }
    /// <summary>Identifier from <see cref="PrinterCapabilities.MediaTypes"/>, such as <c>photographic-glossy</c>, or null to keep the printer default.</summary>
    public string? MediaTypeId { get; set; }
    /// <summary>Prints to the edge of the paper with zero margins; requires <see cref="PrinterCapabilities.SupportsBorderless"/>.</summary>
    /// <remarks>Sheets keep the layout's own margins; set the layout margins to zero for full-bleed content. IPP printers receive <c>media-col</c> margins of 0, and Windows queues the print ticket's
    /// <c>PageBorderless</c> feature.</remarks>
    public bool Borderless { get; set; }
    /// <summary>How a job for a Windows queue reaches the printer. Other printers ignore it.</summary>
    /// <remarks>With <see cref="PrintRoute.Automatic"/>, a queue whose printer accepts PDF over IPP receives the job directly, found from the
    /// queue's IPP port, the WSD device address Windows records as its location, or its Standard TCP/IP host, and asked over <c>ipps://</c>
    /// only. The receipt then names the printer URI, which <see cref="IPrintService.GetJobAsync"/> follows, and the job does not appear
    /// in the Windows queue. Jobs that name a paper source or media type, which are the driver's own identifiers, and file printers always
    /// use the queue.</remarks>
    public PrintRoute Route { get; set; } = PrintRoute.Queue;

    /// <summary>Reject an explicit unencrypted IPP URI. Installed queues manage their own transport.</summary>
    public bool RequireEncryptedIpp { get; set; }
    /// <summary>Refuse settings the destination cannot honor. IPP submissions request attribute fidelity.</summary>
    public bool RequireExactSettings { get; set; }

    internal bool HasMediaOptions => MediaTypeId is not null || Borderless || PaperSourceId is not null;

    internal PrintDeliveryOptions Snapshot() {
        if ((PrinterName == null || string.IsNullOrWhiteSpace(PrinterName))) throw new ArgumentException("A non-empty value is required.", nameof(PrinterName));
        if ((DocumentName == null || string.IsNullOrWhiteSpace(DocumentName))) throw new ArgumentException("A non-empty value is required.", nameof(DocumentName));
        if (PdfPrinterAddress.TryGetIppUri(PrinterName, nameof(PrinterName), out Uri? address) && RequireEncryptedIpp && address!.Scheme != "ipps")
            throw new InvalidOperationException("Encrypted delivery requires an ipps:// printer URI.");
        if (PrinterName.IndexOf('\0') >= 0 || DocumentName.IndexOf('\0') >= 0) throw new ArgumentException("Printer and document names cannot contain null characters.");
        if (Copies is < 1 or > 100) throw new ArgumentOutOfRangeException(nameof(Copies));
        if (!OfficeRuntimeCompatibility.IsDefined(Duplex)) throw new ArgumentOutOfRangeException(nameof(Duplex));
        if (!OfficeRuntimeCompatibility.IsFinite(MaximumRasterDpi) || MaximumRasterDpi is < 72 or > 600) throw new ArgumentOutOfRangeException(nameof(MaximumRasterDpi));
        if (PaperSourceId is not null && ((PaperSourceId == null || string.IsNullOrWhiteSpace(PaperSourceId)) || PaperSourceId.Length > 256 || PaperSourceId.Any(char.IsControl)))
            throw new ArgumentException("The paper-source identifier is invalid.", nameof(PaperSourceId));
        if (MediaTypeId is not null && (string.IsNullOrWhiteSpace(MediaTypeId) || MediaTypeId.Length > 255 || MediaTypeId.Any(char.IsControl)))
            throw new ArgumentException("The media-type identifier is invalid.", nameof(MediaTypeId));
        if (!OfficeRuntimeCompatibility.IsDefined(Quality)) throw new ArgumentOutOfRangeException(nameof(Quality));
        if (!OfficeRuntimeCompatibility.IsDefined(Route)) throw new ArgumentOutOfRangeException(nameof(Route));
        PrintFinishing[] finishings = (Finishings ?? new List<PrintFinishing>()).Distinct().ToArray();
        if (finishings.Length > 32) throw new ArgumentException("At most 32 finishing operations can be requested.", nameof(Finishings));
        foreach (PrintFinishing finishing in finishings)
            if (!OfficeRuntimeCompatibility.IsDefined(finishing)) throw new ArgumentOutOfRangeException(nameof(Finishings));
        return new() { PrinterName = PrinterName, DocumentName = DocumentName, Copies = Copies, Duplex = Duplex, PaperSourceId = PaperSourceId, OutputFilePath = OutputFilePath, MaximumRasterDpi = MaximumRasterDpi,
            RasterizeGrayscale = RasterizeGrayscale, Finishings = finishings.ToList(), Quality = Quality, MediaTypeId = MediaTypeId, Borderless = Borderless,
            Route = Route, RequireExactSettings = RequireExactSettings, RequireEncryptedIpp = RequireEncryptedIpp };
    }
}

/// <summary>Receipt proving that a job was accepted by a print queue or IPP printer.</summary>
/// <remarks>Acceptance does not prove that paper or a virtual-printer file has finished printing. Pass <see cref="PrinterName"/> and <see cref="JobId"/>
/// to <see cref="IPrintService.GetJobAsync"/> to follow the job.</remarks>
public sealed record PrintSubmission(string PrinterName, string JobId, int SheetCount, int Copies, string? OutputFilePath) {
    /// <summary>Windows accepted an XPS package through the queue.</summary>
    public bool UsedXps { get; init; }
    /// <summary>Local staging cleanup problem after acceptance; the receipt remains valid and the job must not be resubmitted.</summary>
    public string? CleanupWarning { get; init; }
    /// <summary>Requested job attributes, such as <c>sides</c> or <c>media</c>, that the printer ignored, substituted or does not support.</summary>
    public IReadOnlyList<string> IgnoredAttributes { get; init; } = [];
}

/// <summary>A delivery failure after submission began; retrying may print duplicate pages.</summary>
public sealed class PrintDeliveryException : IOException {
    /// <summary>Creates an uncertain-delivery result for a printer provider after submission started.</summary>
    public PrintDeliveryException(string? jobId, Exception inner) : base(
        "Printer delivery was interrupted after submission began. Check the printer queue before retrying; some pages may already have printed.", inner) => JobId = jobId;
    /// <summary>Known spooler job identifier, or null if the acknowledgement was interrupted.</summary>
    public string? JobId { get; }
}

/// <summary>Printer discovery, job delivery and job tracking. Transports receive the job content and the delivery options.</summary>
/// <remarks>Every member that takes a printer name also accepts an <c>ipp://</c> or <c>ipps://</c> printer URI.</remarks>
public interface IPrintService {
    /// <summary>Lists installed queues without changing printer settings.</summary>
    Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default);
    /// <summary>Reports the selected printer's media, trays and features without changing printer settings.</summary>
    Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default);
    /// <summary>Submits a composed job and returns an acceptance receipt.</summary>
    Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default);
    /// <summary>Reads the current state of a submitted job.</summary>
    /// <param name="printerName">The receipt's <see cref="PrintSubmission.PrinterName"/>.</param>
    /// <param name="jobId">The receipt's <see cref="PrintSubmission.JobId"/>.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    Task<PrintJobSnapshot> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default);
    /// <summary>Reads the printer's current state: idle, processing or stopped, with reasons such as <c>media-empty</c> or <c>paused</c>.</summary>
    /// <param name="printerName">Installed queue name, or an <c>ipp://</c> or <c>ipps://</c> printer URI.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default);
    /// <summary>Asks the queue to cancel a job and returns its state afterwards. A job that has already finished is reported unchanged.</summary>
    /// <param name="printerName">The receipt's <see cref="PrintSubmission.PrinterName"/>.</param>
    /// <param name="jobId">The receipt's <see cref="PrintSubmission.JobId"/>.</param>
    /// <param name="cancellationToken">Cancels the request; the job may already be canceled.</param>
    Task<PrintJobSnapshot> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default);
}

/// <summary>Credentials and certificate trust for IPP printers and CUPS schedulers.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PrintServiceOptions {
    /// <summary>Credentials for printers that ask for HTTP Digest or Basic authentication, or null to answer none.</summary>
    /// <remarks>A <see cref="NetworkCredential"/> applies to every printer; a <see cref="CredentialCache"/> scopes credentials to printer
    /// addresses (the <c>http://</c> or <c>https://</c> form of the printer URI) and schemes. Basic is answered only over <c>ipps://</c> or to the
    /// CUPS scheduler on this host, so a password never crosses a network unencrypted. The local CUPS scheduler's own <c>Local</c> and
    /// <c>PeerCred</c> authentication needs no credentials.</remarks>
    public ICredentials? Credentials { get; set; }
    /// <summary>SHA-256 fingerprints of <c>ipps://</c> printer certificates to trust although this system does not, such as a printer's self-signed certificate.</summary>
    /// <remarks>Hexadecimal, with or without colons. A connection that fails certificate validation names the fingerprint the printer presented.</remarks>
    public IList<string> TrustedCertificateFingerprints { get; set; } = new List<string>();

    internal IppSecurity CreateSecurity() => new(Credentials, (TrustedCertificateFingerprints ?? new List<string>()).ToArray());
}

/// <summary>Delivers print jobs to IPP printers by URI, to CUPS queues through the local scheduler, and to Windows queues through GDI.</summary>
/// <remarks>
/// IPP printers receive vector PDF when they accept <c>application/pdf</c>, and PWG raster otherwise. Grayscale jobs stay vector PDF only for printers that also
/// list the <c>monochrome</c> print-color-mode, unless <see cref="PrintDeliveryOptions.RasterizeGrayscale"/> is set. CUPS queues are reached over IPP at the
/// local scheduler; when the scheduler is not reachable that way, or the queue is a discovered destination that the scheduler has not created yet,
/// the CUPS command-line tools deliver the PDF instead. Windows queues receive raster sheets at the device resolution.
/// </remarks>
public sealed partial class PrintService : IPrintService {
    private readonly CupsScheduler _cups;
    private readonly IppSecurity _security;
    private readonly PrinterCapabilityCache _capabilities = new();
    private readonly WindowsDirectRoute _direct;

    /// <summary>Creates a service that uses the local CUPS scheduler where one is installed.</summary>
    public PrintService() : this(CupsScheduler.Local) { }

    /// <summary>Creates a service with credentials and trusted certificates for IPP printers.</summary>
    /// <exception cref="ArgumentException">A trusted fingerprint is not 64 hexadecimal digits.</exception>
    public PrintService(PrintServiceOptions options) : this(CupsScheduler.Local, (options ?? throw new ArgumentNullException(nameof(options))).CreateSecurity()) { }

    internal PrintService(CupsScheduler cups, IppSecurity? security = null, WindowsDirectRoute? direct = null) {
        _security = security ?? IppSecurity.None;
        _cups = cups.WithSecurity(_security);
        _direct = direct ?? new WindowsDirectRoute(FindWindowsDeviceUris);
    }

    private static IReadOnlyList<Uri> FindWindowsDeviceUris(string queue, CancellationToken token) =>
        OfficeRuntimeCompatibility.IsWindows ? WindowsPdfPrinter.FindDeviceUris(queue, token) : [];

    /// <inheritdoc />
    public Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default) {
        ValidatePrinterName(printerName, nameof(printerName));
        cancellationToken.ThrowIfCancellationRequested();
        if (PdfPrinterAddress.TryGetIppUri(printerName, nameof(printerName), out Uri? uri))
            return IppPdfPrinter.GetCapabilitiesAsync(IppPrinterEndpoint.ForUri(printerName, uri!, null, _security), _capabilities, cancellationToken);
        return OfficeRuntimeCompatibility.IsWindows
            ? WindowsPdfPrinter.GetCapabilitiesAsync(printerName, _capabilities, cancellationToken)
            : CupsPdfPrinter.GetCapabilitiesAsync(_cups, printerName, _capabilities, cancellationToken);
    }

    /// <inheritdoc />
    public Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default) =>
        OfficeRuntimeCompatibility.IsWindows
            ? WindowsPdfPrinter.GetPrintersAsync(cancellationToken)
            : CupsPdfPrinter.GetPrintersAsync(_cups, cancellationToken);

    /// <inheritdoc />
    /// <remarks>Printer capabilities read by <see cref="GetCapabilitiesAsync"/> or an earlier submission within the last minute are reused.
    /// A failed submission discards them, so the next attempt reads the printer again.</remarks>
    public Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(job);
        ArgumentNullException.ThrowIfNull(options);
        PrintDeliveryOptions snapshot = options.Snapshot();
        cancellationToken.ThrowIfCancellationRequested();
        _ = PdfPrinterAddress.TryGetIppUri(snapshot.PrinterName, nameof(options), out Uri? uri);
        return SubmitAsync(job, snapshot, uri, cancellationToken);
    }

    private async Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions snapshot, Uri? uri, CancellationToken cancellationToken) {
        try {
            if (uri is not null)
                return await IppPdfPrinter.SubmitAsync(IppPrinterEndpoint.ForUri(snapshot.PrinterName, uri, null, _security), job, snapshot, _capabilities, cancellationToken).ConfigureAwait(false);
            if (OfficeRuntimeCompatibility.IsWindows && WindowsDirectRoute.Applies(snapshot) &&
                await _direct.FindAsync(snapshot.PrinterName, _security, _capabilities, cancellationToken).ConfigureAwait(false) is { } device) {
                try {
                    return await IppPdfPrinter.SubmitAsync(device, job, snapshot, _capabilities, cancellationToken).ConfigureAwait(false);
                } catch (Exception error) when (error is IppException or NotSupportedException) {
                    // Planning, connection or definitive refusal. The IPP client wraps uncertain sends in PrintDeliveryException.
                    _direct.Forget(snapshot.PrinterName);
                    _capabilities.Remove(device.PrinterName);
                }
            }
            return await (OfficeRuntimeCompatibility.IsWindows
                ? WindowsPdfPrinter.SubmitAsync(job, snapshot, _capabilities, cancellationToken)
                : CupsPdfPrinter.SubmitAsync(_cups, job, snapshot, _capabilities, cancellationToken)).ConfigureAwait(false);
        } catch {
            _capabilities.Remove(snapshot.PrinterName);
            throw;
        }
    }

    /// <inheritdoc />
    public Task<PrintJobSnapshot> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) {
        ValidateJob(printerName, jobId);
        cancellationToken.ThrowIfCancellationRequested();
        if (PdfPrinterAddress.TryGetIppUri(printerName, nameof(printerName), out Uri? uri))
            return IppPdfPrinter.GetJobAsync(IppPrinterEndpoint.ForUri(printerName, uri!, null, _security), jobId, cancellationToken);
        return OfficeRuntimeCompatibility.IsWindows
            ? WindowsPdfPrinter.GetJobAsync(printerName, jobId, cancellationToken)
            : CupsPdfPrinter.GetJobAsync(_cups, printerName, jobId, cancellationToken);
    }

    /// <inheritdoc />
    public Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default) {
        ValidatePrinterName(printerName, nameof(printerName));
        cancellationToken.ThrowIfCancellationRequested();
        if (PdfPrinterAddress.TryGetIppUri(printerName, nameof(printerName), out Uri? uri))
            return IppPdfPrinter.GetPrinterStatusAsync(IppPrinterEndpoint.ForUri(printerName, uri!, null, _security), cancellationToken);
        return OfficeRuntimeCompatibility.IsWindows
            ? WindowsPdfPrinter.GetPrinterStatusAsync(printerName, cancellationToken)
            : CupsPdfPrinter.GetPrinterStatusAsync(_cups, printerName, cancellationToken);
    }

    /// <inheritdoc />
    public Task<PrintJobSnapshot> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) {
        ValidateJob(printerName, jobId);
        cancellationToken.ThrowIfCancellationRequested();
        if (PdfPrinterAddress.TryGetIppUri(printerName, nameof(printerName), out Uri? uri))
            return IppPdfPrinter.CancelJobAsync(IppPrinterEndpoint.ForUri(printerName, uri!, null, _security), jobId, cancellationToken);
        return OfficeRuntimeCompatibility.IsWindows
            ? WindowsPdfPrinter.CancelJobAsync(printerName, jobId, cancellationToken)
            : CupsPdfPrinter.CancelJobAsync(_cups, printerName, jobId, cancellationToken);
    }

    private static void ValidatePrinterName(string printerName, string parameter) {
        if (printerName == null || string.IsNullOrWhiteSpace(printerName)) throw new ArgumentException("A non-empty value is required.", parameter);
        if (printerName.IndexOf('\0') >= 0) throw new ArgumentException("The printer name is invalid.", parameter);
    }

    private static void ValidateJob(string printerName, string jobId) {
        ValidatePrinterName(printerName, nameof(printerName));
        if (jobId == null || jobId.Length is 0 or > 256 || jobId.Any(char.IsControl) || jobId.Any(char.IsWhiteSpace))
            throw new ArgumentException("The job identifier is invalid.", nameof(jobId));
    }
}

/// <summary>Recognizes printer URIs among printer names.</summary>
internal static class PdfPrinterAddress {
    /// <summary>Returns true for an ipp:// or ipps:// name; such a name must be a valid printer URI.</summary>
    internal static bool TryGetIppUri(string printerName, string parameter, out Uri? uri) {
        uri = null;
        if (!printerName.StartsWith("ipp://", StringComparison.OrdinalIgnoreCase) && !printerName.StartsWith("ipps://", StringComparison.OrdinalIgnoreCase)) return false;
        if (!Uri.TryCreate(printerName, UriKind.Absolute, out Uri? parsed) || string.IsNullOrEmpty(parsed.Host) ||
            !string.IsNullOrEmpty(parsed.UserInfo) || !string.IsNullOrEmpty(parsed.Fragment) || parsed.AbsoluteUri.Length > 1023)
            throw new ArgumentException("A printer URI needs a host and cannot contain credentials or a fragment.", parameter);
        uri = parsed;
        return true;
    }
}
