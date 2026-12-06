namespace OfficeIMO.Reporting.Model;

/// <summary>Defines the grouping and measures for a chart over the report's selected records.</summary>
internal sealed record ReportChartGrid(string Dataset, ReportRecordGroup Group, IReadOnlyList<ReportRecordSummary> Summaries);

internal readonly record struct ReportChartPoint(string Label, double X, double Y, double? Size);
