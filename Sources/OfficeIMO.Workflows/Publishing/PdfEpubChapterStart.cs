namespace OfficeIMO.Workflows;

/// <summary>A chapter start in the prepared PDF-to-EPUB manuscript.</summary>
public sealed class PdfEpubChapterStart {
    /// <summary>Creates a chapter start at a manuscript block.</summary>
    public PdfEpubChapterStart(int pageOccurrence, int blockNumber, string title) {
        if (pageOccurrence < 1) throw new ArgumentOutOfRangeException(nameof(pageOccurrence));
        if (blockNumber < 1) throw new ArgumentOutOfRangeException(nameof(blockNumber));
        if (string.IsNullOrWhiteSpace(title)) throw new ArgumentException("A chapter title is required.", nameof(title));
        PageOccurrence = pageOccurrence;
        BlockNumber = blockNumber;
        Title = title.Trim();
    }

    /// <summary>One-based occurrence in the selected page order, including repeated and fixed-layout pages.</summary>
    public int PageOccurrence { get; }
    /// <summary>One-based direct content block in the reflowed page, after text cleanup.</summary>
    public int BlockNumber { get; }
    /// <summary>Title for the chapter document and its primary navigation entry.</summary>
    public string Title { get; }
}
