namespace OfficeIMO.Visio;

// Immutable binary content follows shape trees; page/master stores also retain opaque XML resources.
internal sealed class VisioForeignResource {
    internal string RelationshipId { get; set; } = string.Empty;
    internal string RelationshipType { get; set; } = string.Empty;
    internal string ContentType { get; set; } = string.Empty;
    /// <summary>Extension of the stored part. An embedded object keeps it, such as .xlsx.</summary>
    internal string Extension { get; set; } = ".bin";
    internal byte[] Bytes { get; set; } = Array.Empty<byte>();
    /// <summary>The picture that shows an embedded object, which Visio links from the part of the object.</summary>
    internal VisioForeignResource? Preview { get; set; }
}

public partial class VisioPage {
    internal List<VisioForeignResource> ForeignResources { get; } = new();
}
