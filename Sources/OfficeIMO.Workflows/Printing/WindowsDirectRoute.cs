using System.Net.Http;

namespace OfficeIMO.Workflows;

/// <summary>
/// Finds a Windows queue's printer on the network when it accepts PDF over IPP, so the job can go to it as PDF instead of as one bitmap
/// per sheet through the driver. The answer, including "none", is kept for a while so each submission does not ask again.
/// </summary>
internal sealed class WindowsDirectRoute {
    internal static readonly TimeSpan Lifetime = TimeSpan.FromMinutes(10);
    internal static readonly TimeSpan ProbeTimeout = TimeSpan.FromSeconds(3);
    private const string Pdf = "application/pdf";

    private readonly PrinterCapabilityCache _routes;
    private readonly Func<string, CancellationToken, IReadOnlyList<Uri>> _findUris;
    private readonly Func<HttpMessageHandler>? _createHandler;

    private sealed record Found(Uri? PrinterUri);

    internal WindowsDirectRoute(Func<string, CancellationToken, IReadOnlyList<Uri>> findUris, PrinterCapabilityCache? routes = null,
        Func<HttpMessageHandler>? createHandler = null) {
        _findUris = findUris;
        _routes = routes ?? new PrinterCapabilityCache(Lifetime, System.Diagnostics.Stopwatch.GetTimestamp);
        _createHandler = createHandler;
    }

    /// <summary>
    /// Returns the endpoint of the queue's printer when it answers IPP, accepts jobs and lists <c>application/pdf</c>; its capabilities are
    /// stored in <paramref name="capabilities"/> under the printer URI for the submission that follows. Returns null otherwise.
    /// </summary>
    internal async Task<IppPrinterEndpoint?> FindAsync(string queue, IppSecurity security, PrinterCapabilityCache capabilities, CancellationToken token) {
        if (_routes.TryGet(queue, out Found known))
            return known.PrinterUri is null ? null : IppPrinterEndpoint.ForUri(known.PrinterUri.AbsoluteUri, known.PrinterUri, _createHandler, security);
        IReadOnlyList<Uri> candidates = await Task.Run(() => _findUris(queue, token), token).ConfigureAwait(false);
        foreach (Uri candidate in candidates) {
            if (candidate.Scheme != "ipps") continue;
            var probe = IppPrinterEndpoint.ForUri(candidate.AbsoluteUri, candidate, _createHandler, security);
            IppPrinterCapabilities printer;
            try {
                probe.RequestTimeout = ProbeTimeout;
                using IppPrintClient client = probe.CreateClient();
                printer = await client.GetCapabilitiesAsync(token).ConfigureAwait(false);
                probe.RequestTimeout = null;
            } catch (Exception error) when (error is not OperationCanceledException || !token.IsCancellationRequested) {
                continue; // Not reachable, not IPP, an untrusted certificate or a refused password: keep the installed queue.
            }
            if (printer.IsAcceptingJobs == false || !printer.DocumentFormats.Contains(Pdf, StringComparer.OrdinalIgnoreCase)) continue;
            capabilities.Set(probe.PrinterName, printer);
            _routes.Set(queue, new Found(candidate));
            return probe;
        }
        _routes.Set(queue, new Found(null));
        return null;
    }

    /// <summary>Forgets the queue's route after a direct submission failed, so the next one asks again.</summary>
    internal void Forget(string queue) => _routes.Remove(queue);

    /// <summary>Whether the request can go to the device: queue-specific tray and media-type identifiers and output files need the driver.</summary>
    internal static bool Applies(PdfPrintDeliveryOptions options) =>
        options.Route == PdfPrintRoute.Automatic && options.PaperSourceId is null && options.MediaTypeId is null &&
        (options.OutputFilePath == null || string.IsNullOrWhiteSpace(options.OutputFilePath));
}
