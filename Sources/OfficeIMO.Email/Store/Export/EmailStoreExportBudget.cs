using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>The message bytes one store export may still write, and the progress it reports.</summary>
internal sealed class EmailStoreExportBudget {
    private readonly long _maximum;
    private long _written;

    internal EmailStoreExportBudget(long maximum) => _maximum = maximum;

    private OfficeLimitExceededException? _failure;

    /// <summary>Whether a message no longer fitted, which ends the export.</summary>
    internal bool Exceeded => _failure != null;

    /// <summary>Reports the size limit to the caller once the export has cleaned up after itself.</summary>
    internal void ThrowIfExceeded() {
        if (_failure != null) throw EmailLimit.Exceeded(_failure.LimitName, _failure.Actual ?? _maximum, _maximum);
    }

    /// <summary>Refuses a message that does not fit in what is left.</summary>
    internal void EnsureFits(long bytes) {
        long total = checked(_written + bytes);
        if (total > _maximum) {
            throw _failure = EmailLimit.Exceeded(nameof(OfficeOutputOptions.MaxOutputBytes), total, _maximum);
        }
    }

    /// <summary>Counts a message once it is in the output. One that could not be written uses nothing.</summary>
    internal void Add(long bytes) => _written += bytes;

    internal void ReportItem(OfficeOutputOptions options, int count, string destination) =>
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, count,
            destinationPath: destination, completedBytes: _written));

    internal void ReportCompleted(OfficeOutputOptions options, int count, string destination) =>
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, count, count,
            destinationPath: destination, completedBytes: _written));
}
