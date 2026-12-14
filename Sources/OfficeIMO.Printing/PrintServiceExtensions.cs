namespace OfficeIMO.Printing;

/// <summary>Prints documents and follows jobs through any <see cref="IPrintService"/>.</summary>
public static partial class PrintServiceExtensions {
    /// <summary>Prints a PDF, XPS, PNG or JPEG file.</summary>
    /// <param name="printers">Printer service that delivers the job.</param>
    /// <param name="path">File to print.</param>
    /// <param name="printerName">Installed queue name or printer URI, or null for the default printer.</param>
    /// <param name="cancellationToken">Cancels reading, composition or submission.</param>
    /// <exception cref="FileNotFoundException">The file does not exist.</exception>
    /// <exception cref="OfficePasswordException">The PDF needs a password, or the supplied one is wrong.</exception>
    /// <exception cref="OfficeIMO.Pdf.PdfEncryptionException">The PDF uses unsupported encryption.</exception>
    /// <exception cref="PrinterException">The document could not be read or printed.</exception>
    public static Task<PrintResult> PrintAsync(this IPrintService printers, string path, string? printerName = null, CancellationToken cancellationToken = default) =>
        printers.PrintAsync(PrintRequest.FromFile(path, printerName), cancellationToken);

    /// <summary>Prints a document with its own layout and delivery settings.</summary>
    /// <param name="printers">Printer service that delivers the job.</param>
    /// <param name="request">Document, layout and delivery settings.</param>
    /// <param name="cancellationToken">Cancels reading, composition or submission.</param>
    /// <exception cref="PrinterException">The document could not be printed. When <see cref="PrinterException.Reason"/> is
    /// <see cref="PrinterFailureReason.DeliveryUncertain"/>, check the queue before retrying.</exception>
    public static async Task<PrintResult> PrintAsync(this IPrintService printers, PrintRequest request, CancellationToken cancellationToken = default) {
        PreparedPrint prepared = await printers.PrepareAsync(request, cancellationToken).ConfigureAwait(false);
        return await prepared.SubmitAsync(cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Checks the document, layout and settings against the printer without printing.</summary>
    public static async Task<PrintPreflight> PreflightAsync(this IPrintService printers, PrintRequest request, CancellationToken cancellationToken = default) {
        PreparedPrint prepared = await printers.PrepareAsync(request, cancellationToken).ConfigureAwait(false);
        return await prepared.PreflightAsync(cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reads the document and composes its sheets once, for preview, preflight and printing.</summary>
    /// <remarks>When the layout names no paper, the printer is asked for its default.</remarks>
    public static async Task<PreparedPrint> PrepareAsync(this IPrintService printers, PrintRequest request, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(request);
        cancellationToken.ThrowIfCancellationRequested();
        // Later changes to the request do not affect the prepared job.
        PrintLayoutOptions layout = request.Layout.Snapshot();
        PrintJobOptions limits = request.JobOptions?.Snapshot() ?? new PrintJobOptions();
        PrintDeliveryOptions delivery = request.Delivery.Snapshot();
        PrintInput input = request.Input;
        PrintInput.Opened opened = await input.OpenAsync(request.PdfPassword, request.PermissionPolicy, limits, cancellationToken).ConfigureAwait(false);
        try {
            delivery = await printers.ResolveAsync(delivery, input.Name, cancellationToken).ConfigureAwait(false);
            layout.PaperSize ??= (await printers.GetCapabilitiesAsync(delivery.Printer, cancellationToken).ConfigureAwait(false)).DefaultMedia?.Size;
            PrintJob job = PdfPrintJobComposer.Compose(opened.Document, layout, limits, input.Location, cancellationToken);
            return new PreparedPrint(printers, job, delivery, opened.Conversion);
        } finally {
            if (opened.IsOwned) opened.Document.Dispose();
        }
    }

    /// <summary>Returns the installed queue marked as default, or null if none is configured.</summary>
    public static async Task<PrinterInfo?> GetDefaultPrinterAsync(this IPrintService printers, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        return (await printers.GetPrintersAsync(cancellationToken).ConfigureAwait(false)).FirstOrDefault(printer => printer.IsDefault);
    }

    /// <summary>Names the default printer and the job where the caller left them out.</summary>
    internal static async Task<PrintDeliveryOptions> ResolveAsync(this IPrintService printers, PrintDeliveryOptions delivery, string? documentName, CancellationToken token) {
        PrintDeliveryOptions resolved = delivery.Snapshot();
        resolved.DocumentName ??= string.IsNullOrWhiteSpace(documentName) ? null : documentName;
        resolved.PrinterName ??= (await printers.GetDefaultPrinterAsync(token).ConfigureAwait(false))?.Name
            ?? throw new PrinterException(PrinterFailureReason.PrinterNotFound, "No default printer is configured. Name a printer.");
        return resolved;
    }

    /// <summary>Gets the current state of a submitted job.</summary>
    public static Task<PrintJobStatus> GetJobAsync(this IPrintService printers, PrintSubmission receipt, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(receipt);
        return printers.GetJobAsync(receipt.PrinterName, receipt.JobId, cancellationToken);
    }

    /// <summary>Requests cancellation of a submitted job.</summary>
    public static Task<PrintJobStatus> CancelJobAsync(this IPrintService printers, PrintSubmission receipt, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(receipt);
        return printers.CancelJobAsync(receipt.PrinterName, receipt.JobId, cancellationToken);
    }

    /// <summary>Waits until a submitted job finishes, is canceled or is aborted.</summary>
    /// <exception cref="TimeoutException">The job had not finished when the timeout elapsed.</exception>
    public static Task<PrintJobStatus> WaitForJobAsync(this IPrintService printers, PrintSubmission receipt,
        TimeSpan timeout, TimeSpan? pollInterval = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(receipt);
        return printers.WaitForJobAsync(receipt.PrinterName, receipt.JobId, timeout, pollInterval, cancellationToken);
    }

    /// <summary>Follows the state changes of a submitted job until it finishes.</summary>
    /// <exception cref="TimeoutException">The job had not finished when the timeout elapsed.</exception>
    public static IAsyncEnumerable<PrintJobStatus> WatchJobAsync(this IPrintService printers, PrintSubmission receipt,
        TimeSpan timeout, TimeSpan? pollInterval = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(receipt);
        return printers.WatchJobAsync(receipt.PrinterName, receipt.JobId, timeout, pollInterval, cancellationToken);
    }
}
