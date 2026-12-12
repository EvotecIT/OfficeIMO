namespace OfficeIMO.Workflows;

public static partial class PrintServiceExtensions {
    /// <summary>Returns the installed queue marked as default, or null if none is configured.</summary>
    public static async Task<PrinterInfo?> GetDefaultPrinterAsync(this IPrintService printers, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        return (await printers.GetPrintersAsync(cancellationToken).ConfigureAwait(false)).FirstOrDefault(p => p.IsDefault);
    }

    /// <summary>Gets the current state using the queue and job identifier returned by submission.</summary>
    public static Task<PrintJobSnapshot> GetJobAsync(this IPrintService printers, PrintSubmission receipt,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(receipt);
        return printers.GetJobAsync(receipt.PrinterName, receipt.JobId, cancellationToken);
    }

    /// <summary>Requests cancellation using the queue and job identifier returned by submission.</summary>
    public static Task<PrintJobSnapshot> CancelJobAsync(this IPrintService printers, PrintSubmission receipt,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(receipt);
        return printers.CancelJobAsync(receipt.PrinterName, receipt.JobId, cancellationToken);
    }

    /// <summary>Waits for a terminal state using the queue and job identifier returned by submission.</summary>
    public static Task<PrintJobSnapshot> WaitForJobAsync(this IPrintService printers, PrintSubmission receipt,
        TimeSpan timeout, TimeSpan? pollInterval = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(receipt);
        return printers.WaitForJobAsync(receipt.PrinterName, receipt.JobId, timeout, pollInterval, cancellationToken);
    }

    /// <summary>Watches state changes using the queue and job identifier returned by submission.</summary>
    public static IAsyncEnumerable<PrintJobSnapshot> WatchJobAsync(this IPrintService printers, PrintSubmission receipt,
        TimeSpan timeout, TimeSpan? pollInterval = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(printers);
        ArgumentNullException.ThrowIfNull(receipt);
        return printers.WatchJobAsync(receipt.PrinterName, receipt.JobId, timeout, pollInterval, cancellationToken);
    }
}
