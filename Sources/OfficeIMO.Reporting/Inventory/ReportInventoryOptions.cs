namespace OfficeIMO.Reporting;

/// <summary>Controls which formats a report inventory reads and how much work it may do.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReportInventoryOptions {
    /// <summary>Gets or sets whether to inspect child folders.</summary>
    public bool Recurse { get; set; }

    /// <summary>Gets or sets the maximum number of report files inspected concurrently.</summary>
    public int MaxDegreeOfParallelism { get; set; } = 4;

    /// <summary>Gets or sets the maximum number of file and folder entries visited.</summary>
    public int MaxEntries { get; set; } = 50_000;

    /// <summary>Gets or sets the largest source snapshot accepted per report file, in bytes.</summary>
    public int MaxFileBytes { get; set; } = 64 * 1024 * 1024;

    private IReadOnlyList<ReportFormat> _formats = Array.Empty<ReportFormat>();

    /// <summary>Gets or sets the report formats to inspect, such as <c>RdlReport.Format</c>. Setting the list copies it.</summary>
    public IReadOnlyList<ReportFormat> Formats {
        get => _formats;
        set {
            ArgumentNullException.ThrowIfNull(value);
            _formats = value.ToArray();
        }
    }
}
