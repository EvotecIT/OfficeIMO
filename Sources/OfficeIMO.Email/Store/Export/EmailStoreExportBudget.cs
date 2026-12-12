using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>The message bytes one store export may still write, and the progress it reports.</summary>
internal sealed class EmailStoreExportBudget {
    private readonly long _maximum;
    private long _written;

    internal EmailStoreExportBudget(long maximum) => _maximum = maximum;

    /// <summary>Whether a message no longer fitted, which ends the export.</summary>
    internal bool Exceeded { get; private set; }

    /// <summary>Counts a message that is about to be committed, or refuses it.</summary>
    internal void Reserve(long bytes) {
        long total = checked(_written + bytes);
        if (total > _maximum) {
            Exceeded = true;
            throw new EmailLimitExceededException(nameof(OfficeOutputOptions.MaxOutputBytes), total, _maximum);
        }
        _written = total;
    }

    internal void ReportItem(OfficeOutputOptions options, int count, string destination) =>
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, count,
            destinationPath: destination, completedBytes: _written));

    internal void ReportCompleted(OfficeOutputOptions options, int count, string destination) =>
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, count, count,
            destinationPath: destination, completedBytes: _written));
}
