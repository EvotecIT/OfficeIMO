namespace OfficeIMO.Printing;

/// <summary>An installed printer queue.</summary>
/// <param name="Name">Queue name.</param>
/// <param name="IsDefault">Whether it is the system's default printer.</param>
/// <param name="RequiresOutputFile">Whether it writes a file, as Microsoft Print to PDF does, and needs <see cref="PrintDeliveryOptions.OutputFilePath"/>.</param>
public sealed record PrinterInfo(string Name, bool IsDefault, bool RequiresOutputFile) {
    /// <inheritdoc />
    public override string ToString() => Name;
}

/// <summary>What a print job's document was sent as.</summary>
public enum PrintDeliveryFormat {
    /// <summary>Vector PDF.</summary>
    Pdf,
    /// <summary>One raster image per sheet.</summary>
    Raster,
    /// <summary>An XPS package through the Windows queue.</summary>
    Xps
}

/// <summary>Receipt for a job a print queue or IPP printer accepted.</summary>
/// <remarks>Acceptance does not prove that paper or a virtual-printer file has finished printing. Pass the receipt to
/// <see cref="PrintServiceExtensions.GetJobAsync"/> or <c>WaitForJobAsync</c> to follow the job.</remarks>
/// <param name="PrinterName">Queue name or printer URI that has the job.</param>
/// <param name="JobId">The printer's job identifier.</param>
/// <param name="SheetCount">Printed sides per copy.</param>
/// <param name="Copies">Copies requested.</param>
/// <param name="OutputFilePath">File a file printer writes, or null.</param>
public sealed record PrintSubmission(string PrinterName, string JobId, int SheetCount, int Copies, string? OutputFilePath) {
    /// <summary>What the document was sent as.</summary>
    public PrintDeliveryFormat DeliveryFormat { get; init; }
    /// <summary>Temporary files that could not be removed after acceptance. The receipt is still valid; do not submit the job again.</summary>
    public string? CleanupWarning { get; init; }
    /// <summary>Requested settings the printer does not support, so the job prints without them.</summary>
    public IReadOnlyList<PrintSetting> IgnoredSettings { get; init; } = [];
}

/// <summary>Printer discovery, job delivery and job tracking.</summary>
/// <remarks>Every member that takes a printer name also accepts an <c>ipp://</c> or <c>ipps://</c> printer URI, and every member reports a printer
/// failure as a <see cref="PrinterException"/>.</remarks>
public interface IPrintService {
    /// <summary>Lists installed queues without changing printer settings.</summary>
    Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken cancellationToken = default);
    /// <summary>Reports the printer's media, trays and features without changing printer settings.</summary>
    Task<PrinterCapabilities> GetCapabilitiesAsync(string printerName, CancellationToken cancellationToken = default);
    /// <summary>Checks a composed job against the printer without sending the document.</summary>
    Task<PrintPreflight> PreflightAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default);
    /// <summary>Submits a composed job and returns an acceptance receipt.</summary>
    Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default);
    /// <summary>Reads the current state of a submitted job.</summary>
    /// <param name="printerName">The receipt's <see cref="PrintSubmission.PrinterName"/>.</param>
    /// <param name="jobId">The receipt's <see cref="PrintSubmission.JobId"/>.</param>
    /// <param name="cancellationToken">Cancels the query.</param>
    Task<PrintJobStatus> GetJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default);
    /// <summary>Reads the printer's current state: idle, processing or stopped, with reasons such as <c>media-empty</c> or <c>paused</c>.</summary>
    Task<PrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken cancellationToken = default);
    /// <summary>Asks the queue to cancel a job and returns its state afterwards. A job that has already finished is reported unchanged.</summary>
    /// <param name="printerName">The receipt's <see cref="PrintSubmission.PrinterName"/>.</param>
    /// <param name="jobId">The receipt's <see cref="PrintSubmission.JobId"/>.</param>
    /// <param name="cancellationToken">Cancels the request; the job may already be canceled.</param>
    Task<PrintJobStatus> CancelJobAsync(string printerName, string jobId, CancellationToken cancellationToken = default);
}
