using System.Data;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>The rows, parameter values and limits for evaluating a report.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReportData {
    private readonly DataTable? _onlyTable;

    /// <summary>Creates an empty set. Add rows to <see cref="Tables"/> and values to <see cref="Parameters"/>.</summary>
    public ReportData() {
    }

    /// <summary>Creates a set from one table.</summary>
    /// <param name="rows">
    /// The rows. A report with one dataset uses them whatever the table is called; for a report with several datasets the
    /// table name picks the dataset.
    /// </param>
    public ReportData(DataTable rows) {
        ArgumentNullException.ThrowIfNull(rows);
        _onlyTable = rows;
    }

    /// <summary>Creates a set from every table in <paramref name="tables"/>, matched to the report's datasets by table name.</summary>
    /// <exception cref="ArgumentException">A table has no name, or two tables share one.</exception>
    public ReportData(DataSet tables) {
        ArgumentNullException.ThrowIfNull(tables);
        foreach (DataTable table in tables.Tables) {
            if (string.IsNullOrWhiteSpace(table.TableName) || Tables.ContainsKey(table.TableName)) {
                throw new ArgumentException("Every table needs its own name.", nameof(tables));
            }
            Tables.Add(table.TableName, table);
        }
    }

    /// <summary>Gets the rows by dataset name. Names are case-sensitive, and each evaluation works on a copy of the rows.</summary>
    public IDictionary<string, DataTable> Tables { get; } = new Dictionary<string, DataTable>(StringComparer.Ordinal);

    /// <summary>Gets the parameter values.</summary>
    public ReportParameterBindings Parameters { get; private init; } = new();

    /// <summary>Gets or sets the instant shown by the report's print date and time fields.</summary>
    public DateTimeOffset? PrintDate { get; set; }

    /// <summary>Gets or sets when the rows were retrieved, for reports that show it. The offset gives the local time to show.</summary>
    public DateTimeOffset? RefreshedAt { get; set; }

    /// <summary>Gets or sets the time zone used for print date and time fields. The default is UTC.</summary>
    public TimeZoneInfo TimeZone { get; set; } = TimeZoneInfo.Utc;

    /// <summary>The file name or path the host allows formulas to display. The engine never opens it or infers it from the input.</summary>
    public string? FileName { get; set; }

    /// <summary>The locale label used when the rows were selected. It can differ from the formatting culture.</summary>
    public string? SelectionLocale { get; set; }

    /// <summary>Values the host allows report formulas to read about the viewer. Omit any value that should remain private.</summary>
    /// <remarks>The time zone is a report time zone string, for example <c>UTC,0</c>. No account information is read from the machine.</remarks>
    public (int? Id, string? Name, string? TimeZone) EnterpriseUser { get; set; }

    /// <summary>Gets or sets the maximum total rows one evaluation may read.</summary>
    public int MaxRows { get; set; } = 100_000;

    /// <summary>Gets or sets the maximum total cells one evaluation may read.</summary>
    public int MaxCells { get; set; } = 2_000_000;

    /// <summary>Gets or sets the maximum work units per evaluation, including row visits, layout operations and written characters.</summary>
    public int MaxWork { get; set; } = 2_000_000;

    /// <summary>Gets or sets the maximum pages one evaluation may lay out.</summary>
    public int MaxPages { get; set; } = 1_000;

    /// <summary>Gets or sets the callback that supplies child rows for subreports without saved data.</summary>
    /// <remarks>
    /// It runs once per subreport occurrence and the returned rows are copied. Return a table with the requested
    /// <see cref="ReportSubreportRequest.Columns"/>; returning <see langword="null"/> reports the child rows as missing.
    /// An asynchronous save calls it on a background thread.
    /// </remarks>
    public Func<ReportSubreportRequest, CancellationToken, DataTable?>? SubreportResolver { get; set; }

    /// <summary>The formatting culture used when the output options name none.</summary>
    internal System.Globalization.CultureInfo? Culture { get; set; }

    /// <summary>Finds the table for a dataset: an exact name first, then the one table the caller passed without naming a dataset.</summary>
    internal DataTable? Find(string datasetName, int datasetCount) =>
        Tables.TryGetValue(datasetName, out var table) ? table
            : _onlyTable is { } only && (datasetCount == 1 || only.TableName == datasetName) ? only : null;

    /// <summary>Resolves the rows of each dataset and checks them against the limits without copying them.</summary>
    internal (Dictionary<string, DataTable> Tables, long Rows, long Cells) Resolve(IReadOnlyList<ReportDataset> datasets, bool requireAll) {
        if (MaxRows <= 0 || MaxPages <= 0 || MaxCells <= 0 || MaxWork <= 0) {
            throw new ArgumentOutOfRangeException("data", "Report limits must be positive.");
        }
        var resolved = new Dictionary<string, DataTable>(StringComparer.Ordinal);
        long rows = 0, cells = 0;
        foreach (var dataset in datasets) {
            var supplied = Find(dataset.Name, datasets.Count);
            if (dataset.SavedRows is not null && supplied is not null) {
                throw new ReportException("REPORT_SAVED_DATA_CONFLICT", dataset.Name,
                    "The report was loaded with its saved data. Load it without saved data to supply other rows.");
            }
            if ((dataset.SavedRows ?? supplied) is not { } table) {
                if (!requireAll) continue;
                throw new ReportException("REPORT_BINDING_MISSING", dataset.Name, $"Supply a table for dataset '{dataset.Name}'.");
            }
            cells += (long)table.Rows.Count * dataset.Fields.Count;
            if (cells > MaxCells) {
                throw ReportLimit.Exceeded("REPORT_CELL_LIMIT", nameof(MaxCells), MaxCells, dataset.Name, $"The report accepts up to {MaxCells} supplied cells.");
            }
            rows += table.Rows.Count;
            if (rows > MaxRows) {
                throw ReportLimit.Exceeded("REPORT_ROW_LIMIT", nameof(MaxRows), MaxRows, dataset.Name, $"The report accepts up to {MaxRows} supplied rows.");
            }
            resolved.Add(dataset.Name, table);
        }
        return (resolved, rows, cells);
    }

    /// <summary>Copies the settings and the supplied rows of the given datasets.</summary>
    internal ReportData Snapshot(IReadOnlyList<ReportDataset> datasets) {
        var copy = new ReportData {
            Parameters = Parameters.Clone(), PrintDate = PrintDate, RefreshedAt = RefreshedAt, TimeZone = TimeZone,
            FileName = FileName, SelectionLocale = SelectionLocale, EnterpriseUser = EnterpriseUser,
            MaxRows = MaxRows, MaxCells = MaxCells, MaxWork = MaxWork, MaxPages = MaxPages, Culture = Culture, SubreportResolver = SubreportResolver
        };
        var resolved = Resolve(datasets, requireAll: false).Tables;
        foreach (var dataset in datasets) {
            if (dataset.SavedRows is null && resolved.TryGetValue(dataset.Name, out var table)) copy.Tables.Add(dataset.Name, CopyRows(table, dataset));
        }
        return copy;
    }

    // Rows often carry more columns than the report reads, and the cell limit counts only the ones it does.
    private static DataTable CopyRows(DataTable source, ReportDataset dataset) {
        var read = new HashSet<string>(dataset.Fields.Values, StringComparer.Ordinal);
        var columns = source.Columns.Cast<DataColumn>().Where(column => read.Contains(column.ColumnName)).ToArray();
        var copy = new DataTable(source.TableName);
        foreach (var column in columns) {
            var added = copy.Columns.Add(column.ColumnName, column.DataType);
            if (column.DataType == typeof(DateTime)) added.DateTimeMode = column.DateTimeMode;
        }
        foreach (DataRow row in source.Rows) {
            if (row.RowState != DataRowState.Deleted) copy.Rows.Add(Array.ConvertAll(columns, column => row[column]));
        }
        return copy;
    }
}

// Keep these immutable values with each prepared run. No host paths or identities are resolved here.
internal readonly struct ReportFormulaContext(ReportData source) {
    internal string? FileName { get; } = source.FileName;
    internal string? SelectionLocale { get; } = source.SelectionLocale;
    internal (int? Id, string? Name, string? TimeZone) EnterpriseUser { get; } = source.EnterpriseUser;
}
