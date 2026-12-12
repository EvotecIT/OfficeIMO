namespace OfficeIMO.Pdf;

/// <summary>Kind of content intersecting a redaction planning area.</summary>
public enum PdfRedactionMatchKind {
    /// <summary>Line-level logical text block.</summary>
    TextBlock = 0,
    /// <summary>Page annotation rectangle.</summary>
    Annotation = 1,
    /// <summary>Image XObject placement rectangle.</summary>
    ImagePlacement = 2,
    /// <summary>Vector path inside nested Form XObject content that the current redaction writer cannot safely remove.</summary>
    VectorPath = 3,
    /// <summary>Form field whose value is cleared. Text holds the field name, never the value.</summary>
    FormField = 4,
    /// <summary>Bookmark title cleared in full. Text is omitted to keep the removed title out of review and evidence.</summary>
    BookmarkTitle = 5
}

/// <summary>Content intersecting a requested redaction area.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfRedactionMatch {
    internal PdfRedactionMatch(
        PdfRedactionMatchKind kind,
        PdfRedactionArea area,
        int pageNumber,
        double x,
        double y,
        double width,
        double height,
        string? text,
        string? subtype,
        int? objectNumber,
        string? resourceName = null,
        PdfImagePlacement? imagePlacement = null) {
        Kind = kind;
        Area = area;
        PageNumber = pageNumber;
        X = x;
        Y = y;
        Width = width;
        Height = height;
        Text = text;
        SourceSubtype = subtype;
        ObjectNumber = objectNumber;
        SourceResourceName = resourceName;
        ImagePlacement = imagePlacement;
    }

    /// <summary>Matched content kind.</summary>
    public PdfRedactionMatchKind Kind { get; }

    /// <summary>Requested redaction area that produced the match.</summary>
    public PdfRedactionArea Area { get; }

    /// <summary>One-based page number.</summary>
    public int PageNumber { get; }

    /// <summary>Matched content left coordinate in page user-space units.</summary>
    public double X { get; }

    /// <summary>Matched content bottom coordinate in page user-space units.</summary>
    public double Y { get; }

    /// <summary>Matched content width in page user-space units.</summary>
    public double Width { get; }

    /// <summary>Matched content height in page user-space units.</summary>
    public double Height { get; }

    /// <summary>Matched text, when available.</summary>
    public string? Text { get; }

    /// <summary>Annotation subtype, when matching an annotation.</summary>
    public string? Subtype => _hideIdentifiers ? null : SourceSubtype;
    internal string? SourceSubtype { get; }

    /// <summary>Related PDF object number, when known.</summary>
    public int? ObjectNumber { get; }

    /// <summary>Related PDF resource name, when matching an image placement.</summary>
    public string? ResourceName => _hideIdentifiers ? null : SourceResourceName;
    internal string? SourceResourceName { get; }

    internal PdfImagePlacement? ImagePlacement { get; }

    // Survive object renumbering, so verification can recognise this image's source data, and any
    // /SMask or /Mask stream it carries, in the output.
    internal IReadOnlyList<string> ImageDataSha256 { get; set; } = Array.Empty<string>();

    private bool _hideIdentifiers;

    internal PdfRedactionMatch WithText(string? text, bool hideIdentifiers = false) => new PdfRedactionMatch(Kind, Area, PageNumber, X, Y, Width, Height,
        text, SourceSubtype, ObjectNumber, SourceResourceName, ImagePlacement) { ImageDataSha256 = ImageDataSha256, _hideIdentifiers = hideIdentifiers };

    internal bool RequiresRemoval => Area.ContentScope == PdfRedactionContentScope.TextAndUnderlay ||
        Kind is PdfRedactionMatchKind.TextBlock or PdfRedactionMatchKind.Annotation or PdfRedactionMatchKind.FormField or PdfRedactionMatchKind.BookmarkTitle;
}
