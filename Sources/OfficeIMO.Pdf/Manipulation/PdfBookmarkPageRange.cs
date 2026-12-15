namespace OfficeIMO.Pdf;

/// <summary>
/// Represents an outline/bookmark-derived page range suitable for PDF splitting.
/// </summary>
public sealed class PdfBookmarkPageRange {
    internal PdfBookmarkPageRange(string title, int level, PdfPageRange pageRange, PdfBookmarkItem outline) {
        Title = title;
        Level = level;
        PageRange = pageRange;
        Bookmark = outline;
    }

    /// <summary>Bookmark text shown by PDF readers.</summary>
    public string Title { get; }

    /// <summary>One-based outline nesting level.</summary>
    public int Level { get; }

    /// <summary>First one-based page covered by this bookmark.</summary>
    public int FirstPage => PageRange.FirstPage;

    /// <summary>Last one-based page covered by this bookmark, inclusive.</summary>
    public int LastPage => PageRange.LastPage;

    internal PdfPageRange PageRange { get; }

    /// <summary>Original outline item used to create the range.</summary>
    public PdfBookmarkItem Bookmark { get; }
}
