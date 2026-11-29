namespace OfficeIMO.Excel;

/// <summary>
/// Identifies a package part created or updated by an Excel metadata operation.
/// </summary>
public sealed class ExcelPackagePartInfo {
    internal ExcelPackagePartInfo(string relationshipId, string uri, string contentType, string relationshipType) {
        RelationshipId = relationshipId;
        Uri = uri;
        ContentType = contentType;
        RelationshipType = relationshipType;
    }

    /// <summary>Gets the relationship identifier used by the owning workbook or worksheet part.</summary>
    public string RelationshipId { get; }

    /// <summary>Gets the package-relative URI of the part.</summary>
    public string Uri { get; }

    /// <summary>Gets the MIME content type of the part.</summary>
    public string ContentType { get; }

    /// <summary>Gets the relationship type that describes the part's role.</summary>
    public string RelationshipType { get; }
}
