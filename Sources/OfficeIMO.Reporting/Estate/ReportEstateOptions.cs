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

    /// <summary>Gets the report format implementations to use. The scan snapshots this list before reading files.</summary>
    public IList<ReportEstateFormat> Formats { get; } = new List<ReportEstateFormat>();
}
