namespace OfficeIMO.Pdf;

/// <summary>Reads text stored in streams, once per stream: many annotations or fields can share one.</summary>
internal sealed class PdfTextStreamReader {
    private readonly Dictionary<int, PdfIndirectObject> _objects;
    private readonly PdfReadLimits _limits;
    private readonly Dictionary<PdfStream, string?> _texts = new();
    private readonly Dictionary<PdfStream, string?> _plainTexts = new();

    internal PdfTextStreamReader(Dictionary<int, PdfIndirectObject> objects, PdfReadLimits limits) {
        _objects = objects;
        _limits = limits;
    }

    /// <summary>The stored text, or null when the stream can't be decoded within the limits.</summary>
    internal string? Read(PdfStream stream, CancellationToken cancellationToken) {
        if (!_texts.TryGetValue(stream, out string? text)) {
            text = PdfDocumentDataText.ReadText(_objects, _limits, stream, oversized: null, cancellationToken);
            _texts.Add(stream, text);
        }
        return text;
    }

    /// <summary>The words of a rich text stream without their markup.</summary>
    internal string? ReadPlainText(PdfStream stream, CancellationToken cancellationToken) {
        if (!_plainTexts.TryGetValue(stream, out string? text)) {
            text = PdfFreeTextStyleParser.ExtractPlainText(Read(stream, cancellationToken), cancellationToken);
            _plainTexts.Add(stream, text);
        }
        return text;
    }
}
