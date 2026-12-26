namespace OfficeIMO.Pdf;

/// <summary>What a redaction search has read of the document, so planning the marks it finds does not read it again.</summary>
internal sealed class PdfRedactionSearchReading {
    private readonly Dictionary<int, IReadOnlyList<PdfTextSpan>> _glyphSpans = new();

    /// <param name="document">The searched document, opened with artifact text included.</param>
    internal PdfRedactionSearchReading(PdfReadDocument document) => Document = document;

    internal PdfReadDocument Document { get; }

    /// <summary>The logical reading under the search's layout options, when the search needed one.</summary>
    internal PdfDocumentReadResult? Logical { get; set; }

    /// <summary>The glyph text of a page, hidden layers included. Kept, so ask only for pages that hold a match.</summary>
    internal IReadOnlyList<PdfTextSpan> GetGlyphSpans(int pageNumber, CancellationToken cancellationToken) {
        if (!_glyphSpans.TryGetValue(pageNumber, out IReadOnlyList<PdfTextSpan>? spans)) {
            spans = Document.Pages[pageNumber - 1].GetGlyphTextSpans(includeHiddenOptionalContent: true, cancellationToken: cancellationToken);
            _glyphSpans.Add(pageNumber, spans);
        }
        return spans;
    }
}
