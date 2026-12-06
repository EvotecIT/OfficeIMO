namespace OfficeIMO.Reporting.Model;

/// <summary>Source metadata needed when reauthoring an inert report definition.</summary>
internal sealed record ReportSourceMetadata(string? Author, string? Description, bool HasExternalDataBinding);
