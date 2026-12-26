namespace OfficeIMO.BrowserData;

public sealed partial class BrowserHistory {
    /// <summary>Exports the visits to a CSV, JSON or HTML file.</summary>
    /// <remarks>
    /// The file isn't encrypted and shows what its owner looked at. <see cref="BrowserHistoryLoadOptions.RemoveQueryStrings"/>
    /// removes the query string, the fragment, and a user name and password from every address. Paths and page titles stay, and
    /// can still hold search terms and access tokens.
    /// </remarks>
    /// <param name="path">Destination path. Its extension picks the format unless the options name one.</param>
    /// <param name="options">Export settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export before the destination changes.</param>
    /// <returns>What the export left out or changed.</returns>
    public OfficeConversionReport SaveVisits(string path, BrowserHistorySaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(HistoryTable.Visits, Visits, path, options, cancellationToken);

    /// <summary>Exports the visits to a stream, which stays open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Export settings, or null for CSV.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What the export left out or changed.</returns>
    public OfficeConversionReport SaveVisits(Stream stream, BrowserHistorySaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(HistoryTable.Visits, Visits, stream, options, cancellationToken);

    /// <summary>Exports the download list to a CSV, JSON or HTML file.</summary>
    /// <param name="path">Destination path. Its extension picks the format unless the options name one.</param>
    /// <param name="options">Export settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export before the destination changes.</param>
    /// <returns>What the export left out or changed.</returns>
    public OfficeConversionReport SaveDownloads(string path, BrowserHistorySaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(HistoryTable.Downloads, Downloads, path, options, cancellationToken);

    /// <summary>Exports the download list to a stream, which stays open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Export settings, or null for CSV.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What the export left out or changed.</returns>
    public OfficeConversionReport SaveDownloads(Stream stream, BrowserHistorySaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(HistoryTable.Downloads, Downloads, stream, options, cancellationToken);

    private OfficeConversionReport Save<T>(HistoryTable<T> table, Func<HistoryFindings, CancellationToken, IEnumerable<T>> read, string path,
        BrowserHistorySaveOptions? options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        BrowserHistorySaveOptions settings = BrowserHistorySaveOptions.Snapshot(options);
        BrowserHistoryFormat? named = HistoryWriter.FormatOf(Path.GetExtension(path));
        if (named == null) OfficeDestinationFormat.RequireExtension(path, "history", HistoryWriter.Extensions);
        else if (settings.Format is { } format && format != named) throw new NotSupportedException($"Cannot save {format} to a '{Path.GetExtension(path)}' destination.");
        settings.Format ??= named ?? BrowserHistoryFormat.Csv;
        var saved = new OfficeSaveReport(HistoryFindings.Format);
        long items = 0;
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(settings.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        RefuseLoss(table, read, settings, saved, cancellationToken);
        OfficeFileCommit.WriteAtomically(path, output => items = Write(table, read, output, settings, saved, cancellationToken), cancellationToken, policy);
        return saved.ToPath(path, items);
    }

    private OfficeConversionReport Save<T>(HistoryTable<T> table, Func<HistoryFindings, CancellationToken, IEnumerable<T>> read, Stream stream,
        BrowserHistorySaveOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        BrowserHistorySaveOptions settings = BrowserHistorySaveOptions.Snapshot(options);
        settings.Format ??= BrowserHistoryFormat.Csv;
        var saved = new OfficeSaveReport(HistoryFindings.Format);
        long items = 0;
        RefuseLoss(table, read, settings, saved, cancellationToken);
        OfficeStreamWriter.Write(stream, output => items = Write(table, read, output, settings, saved, cancellationToken), cancellationToken);
        return saved.ToStream(settings.Format.Value.ToString(), items);
    }

    // Entries are written while they are read, so a save that must not lose anything reads them once before it starts.
    private static void RefuseLoss<T>(HistoryTable<T> table, Func<HistoryFindings, CancellationToken, IEnumerable<T>> read, BrowserHistorySaveOptions settings,
        OfficeSaveReport saved, CancellationToken cancellationToken) {
        if (settings.LossPolicy != OfficeLossPolicy.Fail) return;
        var findings = new HistoryFindings();
        foreach (T item in read(findings, cancellationToken)) {
            if (settings.Format == BrowserHistoryFormat.Csv) HistoryWriter.CsvRow(table.Values(item), findings);
            else if (settings.Format == BrowserHistoryFormat.Html) HistoryWriter.HtmlRow(table.Values(item), findings);
        }
        var checkedSave = new OfficeSaveReport(HistoryFindings.Format);
        checkedSave.Add(findings.Diagnostics);
        checkedSave.ThrowIfRefused(settings.LossPolicy, "The history holds entries that can't be exported complete.");
    }

    private long Write<T>(HistoryTable<T> table, Func<HistoryFindings, CancellationToken, IEnumerable<T>> read, Stream output, BrowserHistorySaveOptions settings,
        OfficeSaveReport saved, CancellationToken cancellationToken) {
        var findings = new HistoryFindings();
        HistorySummary? summary = null;
        if (settings.Format == BrowserHistoryFormat.Html && typeof(T) == typeof(BrowserVisit)) {
            summary = new HistorySummary(settings.TimeZone ?? TimeZoneInfo.Local);
            foreach (BrowserVisit visit in GetVisits(cancellationToken)) summary.Add(visit);
        }
        using var limited = new OfficeLimitedWriteStream(output, settings.MaxOutputBytes, leaveOpen: true, cancellationToken: cancellationToken);
        long items = HistoryWriter.Write(table, read(findings, cancellationToken), limited, settings.Format!.Value, Browser, summary, findings);
        saved.Add(findings.Diagnostics);
        return items;
    }
}
