namespace OfficeIMO.Reporting;

public sealed partial class ReportDocument {
    /// <summary>Reads one host-approved query and returns a report with a private snapshot of its rows.</summary>
    /// <remarks>
    /// This operation accepts a Crystal table projection without saved or previously bound data.
    /// The original report stays unchanged. Reading and saving the result never repeats the query.
    /// The engine evaluates record selection, ordering and formulas on the snapshot.
    /// </remarks>
    /// <param name="database">Host mappings and approval for this read.</param>
    /// <param name="data">Parameters, limits and print settings without input tables.</param>
    /// <param name="cancellationToken">Cancels the query and row copy.</param>
    public async Task<ReportDocument> WithDatabaseAsync(ReportDatabase database, ReportData? data = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(database);
        cancellationToken.ThrowIfCancellationRequested();
        data ??= new ReportData();
        if (_bound is not null || _datasets.Count != 1 || data.Tables.Count != 0 || data.Find(_datasets[0].Name, 1) is not null
            || _datasets[0].SavedRows is not null) {
            throw new ReportException("REPORT_DATABASE_SOURCE", "Report",
                "A database read requires a single dataset without attached, supplied or saved rows.");
        }
        ArgumentNullException.ThrowIfNull(data.TimeZone);
        var snapshot = data.Snapshot(_datasets);
        var parameters = snapshot.Parameters.Snapshot(Parameters, cancellationToken, snapshot.MaxWork);
        var query = database.Plan(_datasets[0], parameters, snapshot.MaxWork, cancellationToken);
        var table = CreateDataTable(query.Dataset);
        try {
            await database.ReadAsync(query, table, snapshot, cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            snapshot.RefreshedAt ??= DateTimeOffset.UtcNow;
            snapshot.Tables.Add(query.Dataset, table);
            return new ReportDocument(this, new ReportBoundData(snapshot));
        } catch {
            table.Dispose();
            throw;
        }
    }
}
