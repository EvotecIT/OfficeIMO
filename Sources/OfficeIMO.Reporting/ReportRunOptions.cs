using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>Application-supplied data and environment for a report run.</summary>
public sealed class ReportRunOptions {
    private readonly Dictionary<string, DataTable> _data = new(StringComparer.Ordinal);

    /// <summary>Gets or sets the application tables by report dataset name. Setting the property copies the entries; preparation snapshots the data.</summary>
    public IReadOnlyDictionary<string, DataTable> Data {
        get => _data;
        set {
            ArgumentNullException.ThrowIfNull(value);
            var entries = value.ToArray();
            _data.Clear();
            foreach (var entry in entries) SetData(entry.Key, entry.Value);
        }
    }

    /// <summary>Binds an application table to the report dataset with the specified name, replacing any earlier table.</summary>
    /// <param name="datasetName">The dataset name declared by the report definition.</param>
    /// <param name="table">The rows to bind. Preparation snapshots them.</param>
    public void SetData(string datasetName, DataTable table) {
        ArgumentException.ThrowIfNullOrWhiteSpace(datasetName);
        ArgumentNullException.ThrowIfNull(table);
        _data[datasetName] = table;
    }

    /// <summary>Binds each table by its exact table name, preserving unrelated existing bindings.</summary>
    public void SetData(DataSet data) {
        ArgumentNullException.ThrowIfNull(data);
        var tables = data.Tables.Cast<DataTable>().ToArray();
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var table in tables) {
            if (string.IsNullOrWhiteSpace(table.TableName) || !names.Add(table.TableName)) {
                throw new ArgumentException("Supply unique, nonempty table names across namespaces.", nameof(data));
            }
        }
        foreach (var table in tables) SetData(table.TableName, table);
    }

    /// <summary>Removes the table bound to the specified dataset name.</summary>
    /// <returns><see langword="true"/> when a table was bound to the name.</returns>
    public bool RemoveData(string datasetName) {
        ArgumentNullException.ThrowIfNull(datasetName);
        return _data.Remove(datasetName);
    }

    /// <summary>Gets caller-supplied parameter values. Preparation validates and snapshots them.</summary>
    public ReportParameterBindings Parameters { get; } = new();

    /// <summary>Gets or sets the culture used for numeric and date display.</summary>
    public CultureInfo? Culture { get; set; }

    /// <summary>Gets or sets the instant used by the report's print date and time fields.</summary>
    public DateTimeOffset? PrintDate { get; set; }

    /// <summary>Gets or sets the last data retrieval instant and its local offset for reports that display refresh metadata.</summary>
    public DateTimeOffset? DataRefreshedAt { get; set; }

    /// <summary>Gets or sets the time zone used for print date and time fields. The default is UTC.</summary>
    public TimeZoneInfo TimeZone { get; set; } = TimeZoneInfo.Utc;

    /// <summary>Gets or sets the maximum total supplied rows the engine may snapshot in one run.</summary>
    public int MaxRows { get; set; } = 100_000;

    /// <summary>Gets or sets the maximum total cells the engine may snapshot in one run.</summary>
    public int MaxDataCells { get; set; } = 2_000_000;

    /// <summary>Gets or sets the maximum work units per run, including row visits, layout operations and emitted characters.</summary>
    public int MaxWork { get; set; } = 2_000_000;

    /// <summary>Gets or sets the maximum pages the engine may allocate in one run.</summary>
    public int MaxPages { get; set; } = 1_000;

    /// <summary>Gets or sets the callback that supplies child rows for subreports without saved child data.</summary>
    /// <remarks>Preparation calls it once per invocation and snapshots the returned rows. Return a table with the
    /// requested <see cref="ReportSubreportRequest.Columns"/>; returning <see langword="null"/> reports the child data as missing.</remarks>
    public Func<ReportSubreportRequest, CancellationToken, DataTable?>? SubreportResolver { get; set; }
}
