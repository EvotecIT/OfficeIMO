using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Model;

/// <summary>A bounded original XML or binary part linked from a projected chart or VBA carrier.</summary>
internal sealed class XlsbProjectedPart {
    internal XlsbProjectedPart(string contentType, byte[] bytes, IReadOnlyDictionary<string, XlsbPackageRelationship> relationships) {
        ContentType = contentType; Bytes = bytes; Relationships = relationships;
    }
    internal string ContentType { get; }
    internal byte[] Bytes { get; }
    /// <summary>What the projection shows of a part that also holds content only the native form keeps, or null when it shows all.</summary>
    internal byte[]? ProjectedBytes { get; set; }
    internal IReadOnlyDictionary<string, XlsbPackageRelationship> Relationships { get; }
}
