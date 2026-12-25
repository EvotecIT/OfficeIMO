namespace OfficeIMO.Pdf;

/// <summary>
/// Reads text stored in streams, once per stream: many annotations or fields can share one. All of it counts toward the
/// total decoding limit, which stops the read when it is reached.
/// </summary>
internal sealed class PdfTextStreamReader {
    private static readonly Encoding StrictUtf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
    private readonly Dictionary<int, PdfIndirectObject> _objects;
    private readonly PdfDecodedStreamBudget _budget;
    private readonly Dictionary<PdfStream, string?> _texts = new();
    private readonly Dictionary<PdfStream, (string? Markup, string? PlainText)> _richTexts = new();
    private readonly HashSet<PdfStream> _oversized = new();

    internal PdfTextStreamReader(Dictionary<int, PdfIndirectObject> objects, PdfDecodedStreamBudget budget) {
        _objects = objects;
        _budget = budget;
    }

    /// <summary>How many streams were too large to read.</summary>
    internal int OversizedCount => _oversized.Count;

    /// <summary>The stored text, or null when the stream is too large or can't be decoded.</summary>
    internal string? Read(PdfStream stream, CancellationToken cancellationToken) {
        if (!_texts.TryGetValue(stream, out string? text)) {
            text = Decode(stream, cancellationToken) is { } bytes ? PdfTextString.Decode(bytes, cancellationToken) : null;
            _texts.Add(stream, text);
        }
        return text;
    }

    /// <summary>The markup of a rich text stream and its words, or nulls when the stream is too large or can't be decoded.</summary>
    internal (string? Markup, string? PlainText) ReadRich(PdfStream stream, CancellationToken cancellationToken) {
        if (!_richTexts.TryGetValue(stream, out (string? Markup, string? PlainText) text)) {
            string? markup = Decode(stream, cancellationToken) is { } bytes ? DecodeMarkup(bytes, cancellationToken) : null;
            text = (markup, PdfFreeTextStyleParser.ExtractPlainText(markup, cancellationToken));
            _richTexts.Add(stream, text);
        }
        return text;
    }

    // Rich text is XML, which is UTF-8 unless it says otherwise. Some files still hold it in a PDF text encoding.
    private static string DecodeMarkup(byte[] bytes, CancellationToken cancellationToken) {
        bool hasByteOrderMark = bytes.Length >= 2 && (bytes[0], bytes[1]) is (0xFE, 0xFF) or (0xFF, 0xFE) or (0xEF, 0xBB);
        if (!hasByteOrderMark) {
            try { return PdfEncoding.DecodeCancellable(StrictUtf8, bytes, 0, bytes.Length, cancellationToken); }
            catch (DecoderFallbackException) { }
        }
        return PdfTextString.Decode(bytes, cancellationToken);
    }

    private byte[]? Decode(PdfStream stream, CancellationToken cancellationToken) {
        if (_oversized.Contains(stream)) return null;
        try {
            return _budget.DecodeRetainedRequired(stream, _objects, int.MaxValue, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf && exception.LimitName == nameof(PdfReadLimits.MaxDecodedStreamBytes)) {
            _oversized.Add(stream);
            return null;
        } catch (InvalidDataException) {
            return null;
        }
    }
}
