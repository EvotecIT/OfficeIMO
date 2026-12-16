namespace OfficeIMO.Pdf;

/// <summary>
/// Authenticated page geometry and capabilities for a document viewer. Logical content and catalog facts come from Read and Inspect.
/// </summary>
public sealed class PdfDocumentViewInfo {
    internal PdfDocumentViewInfo(IReadOnlyList<PdfPageInfo> pages, PdfDocumentSecurityInfo security,
        bool canExtractText, bool canExtractContent) {
        Pages = pages; Security = security; CanExtractText = canExtractText; CanExtractContent = canExtractContent;
    }

    /// <summary>Page geometry in document order. Annotation and widget objects are not included.</summary>
    public IReadOnlyList<PdfPageInfo> Pages { get; }
    /// <summary>Number of viewable pages.</summary>
    public int PageCount => Pages.Count;
    /// <summary>Authenticated security and permission information.</summary>
    public PdfDocumentSecurityInfo Security { get; }
    /// <summary>Whether the current authorization permits text extraction, including accessibility text.</summary>
    public bool CanExtractText { get; }
    /// <summary>Whether the current authorization permits logical content extraction.</summary>
    public bool CanExtractContent { get; }
}
