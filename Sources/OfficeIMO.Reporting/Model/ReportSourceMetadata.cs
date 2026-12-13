namespace OfficeIMO.Reporting.Model;

/// <summary>Source metadata needed when reauthoring an inert report definition.</summary>
internal sealed record ReportSourceMetadata(string? Author, string? Description, bool HasExternalDataBinding) {
    /// <summary>Report-level declarations written back as they were read, such as parameters and embedded pictures.</summary>
    internal IReadOnlyList<System.Xml.Linq.XElement> Declarations { get; init; } = Array.Empty<System.Xml.Linq.XElement>();
}
