using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>Application-supplied data and environment for a report run.</summary>
public sealed class ReportRunOptions {
    /// <summary>Gets the application tables by report dataset name. Preparation snapshots the data.</summary>
    public IDictionary<string, DataTable> Data { get; } = new Dictionary<string, DataTable>(StringComparer.Ordinal);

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

    internal Func<ReportSubreportDataRequest, CancellationToken, DataTable>? SubreportResolver { get; set; }
}
