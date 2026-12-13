using System.Net;

namespace OfficeIMO.Printing;

/// <summary>Encryption, credentials and certificate trust for calls to IPP printers and CUPS schedulers.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PrintServiceOptions {
    /// <summary>Refuses every call, including status and capability queries, that would reach a printer or a remote CUPS scheduler unencrypted.</summary>
    /// <remarks>Printer URIs must then use <c>ipps://</c>. Installed Windows and CUPS queues stay available; the operating system decides how it
    /// connects those to their device.</remarks>
    public bool RequireEncryption { get; set; }
    /// <summary>Credentials for printers that ask for HTTP Digest or Basic authentication, or null to answer none.</summary>
    /// <remarks>A <see cref="NetworkCredential"/> applies to every printer; a <see cref="CredentialCache"/> scopes credentials to printer
    /// addresses (the <c>https://</c> form of the printer URI) and schemes. They are sent only over <c>ipps://</c> or to the CUPS scheduler on
    /// this computer, unless <see cref="AllowUnencryptedCredentials"/> is set.</remarks>
    public ICredentials? Credentials { get; set; }
    /// <summary>Also answers authentication requests over an unencrypted <c>ipp://</c> connection, where others on the network can read or replay them.</summary>
    /// <remarks><see cref="RequireEncryption"/> takes precedence.</remarks>
    public bool AllowUnencryptedCredentials { get; set; }
    /// <summary>SHA-256 fingerprints of <c>ipps://</c> printer certificates to trust although this system does not, such as a printer's self-signed certificate.</summary>
    /// <remarks>Hexadecimal, with or without colons. A connection that fails certificate validation names the fingerprint the printer presented.</remarks>
    public IList<string> TrustedCertificateFingerprints { get; set; } = new List<string>();

    internal IppSecurity CreateSecurity() => new(Credentials, (TrustedCertificateFingerprints ?? new List<string>()).ToArray(), RequireEncryption, AllowUnencryptedCredentials);
}

/// <summary>Prints to Windows queues, CUPS queues and IPP network printers.</summary>
/// <remarks>
/// IPP printers and CUPS queues receive vector PDF when they accept it, and raster sheets otherwise. Windows queues receive an XPS package where the
/// driver supports it, and raster sheets at the device resolution otherwise. One service can be kept and shared between threads.
/// </remarks>
public sealed partial class PrintService : IPrintService {
    private readonly CupsScheduler _cups;
    private readonly IppSecurity _security;
    private readonly PrinterCapabilityCache _capabilities = new();
    private readonly WindowsDirectRoute _direct;

    /// <summary>Creates a service for the printers of this computer and its network.</summary>
    public PrintService() : this(CupsScheduler.Local) { }

    /// <summary>Creates a service with encryption, credential and certificate settings.</summary>
    /// <exception cref="ArgumentException">A trusted fingerprint is not 64 hexadecimal digits.</exception>
    public PrintService(PrintServiceOptions options) : this(CupsScheduler.Local, (options ?? throw new ArgumentNullException(nameof(options))).CreateSecurity()) { }

    internal PrintService(CupsScheduler cups, IppSecurity? security = null, WindowsDirectRoute? direct = null) {
        _security = security ?? IppSecurity.None;
        _cups = cups.WithSecurity(_security);
        _direct = direct ?? new WindowsDirectRoute(FindWindowsDeviceUris);
    }

    private static IReadOnlyList<Uri> FindWindowsDeviceUris(string queue, CancellationToken token) =>
        OfficeRuntimeCompatibility.IsWindows ? WindowsPdfPrinter.FindDeviceUris(queue, token) : [];

    private IppPrinterEndpoint Endpoint(string printerName, Uri uri) => IppPrinterEndpoint.ForUri(printerName, uri, null, _security);

    /// <inheritdoc />
    public Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default) {
        Uri? uri = ValidatePrinterName(printerName, nameof(printerName));
        cancellationToken.ThrowIfCancellationRequested();
        return PrinterException.GuardAsync(() => uri is not null
            ? IppPdfPrinter.GetCapabilitiesAsync(Endpoint(printerName, uri), _capabilities, cancellationToken)
            : OfficeRuntimeCompatibility.IsWindows
                ? WindowsPdfPrinter.GetCapabilitiesAsync(printerName, _capabilities, cancellationToken)
                : CupsPdfPrinter.GetCapabilitiesAsync(_cups, printerName, _capabilities, cancellationToken));
    }

    /// <inheritdoc />
    public Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default) =>
        PrinterException.GuardAsync(() => OfficeRuntimeCompatibility.IsWindows
            ? WindowsPdfPrinter.GetPrintersAsync(cancellationToken)
            : CupsPdfPrinter.GetPrintersAsync(_cups, cancellationToken));

    /// <inheritdoc />
    /// <remarks>Printer capabilities read within the last minute are reused. A failed submission discards them, so the next attempt reads the
    /// printer again.</remarks>
    public async Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) {
        PrintDeliveryOptions delivery = await ResolveAsync(job, options, cancellationToken).ConfigureAwait(false);
        try {
            return await PrinterException.GuardAsync(() => DeliverAsync(job, delivery, cancellationToken)).ConfigureAwait(false);
        } catch {
            _capabilities.Remove(delivery.Printer);
            throw;
        }
    }

    private Task<PrintDeliveryOptions> ResolveAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(job);
        ArgumentNullException.ThrowIfNull(options);
        token.ThrowIfCancellationRequested();
        return this.ResolveAsync(options, job.SourcePath is null ? null : Path.GetFileName(job.SourcePath), token);
    }

    private async Task<PrintSubmission> DeliverAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken token) {
        if (PrinterAddress.TryGetIppUri(options.Printer, nameof(options), out Uri? uri))
            return await IppPdfPrinter.SubmitAsync(Endpoint(options.Printer, uri!), job, options, _capabilities, token).ConfigureAwait(false);
        if (!OfficeRuntimeCompatibility.IsWindows) return await CupsPdfPrinter.SubmitAsync(_cups, job, options, _capabilities, token).ConfigureAwait(false);
        if (WindowsDirectRoute.Applies(options) && await _direct.FindAsync(options.Printer, _security, _capabilities, token).ConfigureAwait(false) is { } device) {
            try {
                return await SubmitDirectAsync(device, job, options, _capabilities, token).ConfigureAwait(false);
            } catch (Exception error) when (IsDefinitiveRefusal(error)) {
                ForgetDirect(options.Printer, device);
            }
        }
        return await WindowsPdfPrinter.SubmitAsync(job, options, _capabilities, token).ConfigureAwait(false);
    }

    /// <summary>Sends the job to a queue's printer only when it supports every setting, because the queue's driver may support more.</summary>
    internal static Task<PrintSubmission> SubmitDirectAsync(IppPrinterEndpoint device, PrintJob job, PrintDeliveryOptions options,
        PrinterCapabilityCache capabilities, CancellationToken token) =>
        IppPdfPrinter.SubmitAsync(device, job, options, capabilities, token, refuseIgnored: true);

    /// <summary>The printer cannot have the job: planning, the connection or the printer itself refused it. An uncertain delivery never falls back.</summary>
    internal static bool IsDefinitiveRefusal(Exception error) =>
        error is IppException or NotSupportedException || error is PrinterException { Reason: not PrinterFailureReason.DeliveryUncertain };

    private void ForgetDirect(string queue, IppPrinterEndpoint device) {
        _direct.Forget(queue);
        _capabilities.Remove(device.PrinterName);
    }

    /// <inheritdoc />
    public Task<PrintJobStatus> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) {
        Uri? uri = ValidateJob(printerName, jobId);
        cancellationToken.ThrowIfCancellationRequested();
        return PrinterException.GuardAsync(() => uri is not null
            ? IppPdfPrinter.GetJobAsync(Endpoint(printerName, uri), jobId, cancellationToken)
            : OfficeRuntimeCompatibility.IsWindows
                ? WindowsPdfPrinter.GetJobAsync(printerName, jobId, cancellationToken)
                : CupsPdfPrinter.GetJobAsync(_cups, printerName, jobId, cancellationToken));
    }

    /// <inheritdoc />
    public Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default) {
        Uri? uri = ValidatePrinterName(printerName, nameof(printerName));
        cancellationToken.ThrowIfCancellationRequested();
        return PrinterException.GuardAsync(() => uri is not null
            ? IppPdfPrinter.GetPrinterStatusAsync(Endpoint(printerName, uri), cancellationToken)
            : OfficeRuntimeCompatibility.IsWindows
                ? WindowsPdfPrinter.GetPrinterStatusAsync(printerName, cancellationToken)
                : CupsPdfPrinter.GetPrinterStatusAsync(_cups, printerName, cancellationToken));
    }

    /// <inheritdoc />
    public Task<PrintJobStatus> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default) {
        Uri? uri = ValidateJob(printerName, jobId);
        cancellationToken.ThrowIfCancellationRequested();
        return PrinterException.GuardAsync(() => uri is not null
            ? IppPdfPrinter.CancelJobAsync(Endpoint(printerName, uri), jobId, cancellationToken)
            : OfficeRuntimeCompatibility.IsWindows
                ? WindowsPdfPrinter.CancelJobAsync(printerName, jobId, cancellationToken)
                : CupsPdfPrinter.CancelJobAsync(_cups, printerName, jobId, cancellationToken));
    }

    /// <summary>Returns the printer URI when the name is one, or null for a queue name.</summary>
    private static Uri? ValidatePrinterName(string printerName, string parameter) {
        if (string.IsNullOrWhiteSpace(printerName)) throw new ArgumentException("A non-empty value is required.", parameter);
        if (printerName.IndexOf('\0') >= 0) throw new ArgumentException("The printer name is invalid.", parameter);
        return PrinterAddress.TryGetIppUri(printerName, parameter, out Uri? uri) ? uri : null;
    }

    private static Uri? ValidateJob(string printerName, string jobId) {
        Uri? uri = ValidatePrinterName(printerName, nameof(printerName));
        if (jobId is null || jobId.Length is 0 or > 256 || jobId.Any(char.IsControl) || jobId.Any(char.IsWhiteSpace))
            throw new ArgumentException("The job identifier is invalid.", nameof(jobId));
        return uri;
    }
}
