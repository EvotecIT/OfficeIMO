namespace OfficeIMO.Pdf;

/// <summary>The height an imported paragraph mark keeps on the page its break ends.</summary>
internal readonly record struct PdfPageBreakMark(double Height);

internal sealed class PageBreakBlock : IPdfBlock {
    internal PageBreakBlock(bool preserveEmptyPage = false, PdfPageBreakMark mark = default) {
        PreserveEmptyPage = preserveEmptyPage;
        Mark = mark;
    }

    internal bool PreserveEmptyPage { get; }
    internal PdfPageBreakMark Mark { get; }
}
