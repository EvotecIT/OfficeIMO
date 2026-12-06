namespace OfficeIMO.Reporting;

/// <summary>Controls format registration, discovery and work limits for a report estate scan.</summary>
public sealed class ReportEstateOptions {
    /// <summary>Gets or sets whether to inspect child folders.</summary>
    public bool Recurse { get; set; }

    /// <summary>Gets or sets the maximum number of report files inspected concurrently.</summary>
    public int MaxDegreeOfParallelism { get; set; } = 4;

    /// <summary>Gets or sets the maximum number of file and folder entries visited.</summary>
    public int MaxEntries { get; set; } = 50_000;

    /// <summary>Gets or sets the largest source snapshot accepted per report file, in bytes.</summary>
    public int MaxFileBytes { get; set; } = 64 * 1024 * 1024;

    private IReadOnlyList<ReportEstateFormat> _formats = Array.Empty<ReportEstateFormat>();

    /// <summary>Gets or sets the report formats to inspect, such as <c>RdlReport.EstateFormat</c>. Setting the list copies it.</summary>
    public IReadOnlyList<ReportEstateFormat> Formats {
        get => _formats;
        set {
            ArgumentNullException.ThrowIfNull(value);
            _formats = value.ToArray();
        }
    }
}
