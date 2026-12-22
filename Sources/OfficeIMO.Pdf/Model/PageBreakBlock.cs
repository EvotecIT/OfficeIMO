namespace OfficeIMO.Pdf;

/// <summary>The height an imported paragraph mark keeps on the page its break ends, and whether it is a paragraph of its own.</summary>
internal readonly record struct PdfPageBreakMark(double Height, bool IsParagraph);

internal sealed class PageBreakBlock : IPdfBlock {
    internal PageBreakBlock(bool preserveEmptyPage = false, PdfPageBreakMark mark = default) {
        PreserveEmptyPage = preserveEmptyPage;
        Mark = mark;
    }

    internal bool PreserveEmptyPage { get; }
    internal PdfPageBreakMark Mark { get; }
}
