using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>Normalized OCR merge result with native overlap evidence and the parsed document.</summary>
public sealed class PdfOcrMergeResult {
    internal PdfOcrMergeResult(PdfDocumentReadResult nativeDocument, PdfDocumentReadResult document, IReadOnlyList<PdfOcrPageMergeResult> pages) {
        NativeDocument = nativeDocument;
        Document = document;
        Pages = pages;
    }
    /// <summary>Native parser logical model used for overlap decisions.</summary>
    public PdfDocumentReadResult NativeDocument { get; }
    /// <summary>
    /// Canonically parsed logical model containing accepted OCR evidence in addition to native content.
    /// Pass this model directly to the Word, Excel, PowerPoint, HTML, RTF, or OpenDocument reverse converters.
    /// </summary>
    public PdfDocumentReadResult Document { get; }
    /// <summary>Number of accepted OCR words across all requested pages.</summary>
    public int AcceptedWordCount => Pages.Sum(static page => page.Words.Count);
    /// <summary>
    /// True when at least one OCR word passed merge filtering and was supplied to the parsed document.
    /// </summary>
    public bool HasAcceptedOcrContent => AcceptedWordCount > 0;
    /// <summary>Requires accepted recognition content before exporting an editable or searchable artifact.</summary>
    /// <remarks>A successful check establishes the presence of content, not recognition accuracy or completeness.
    /// Inspect confidence exclusions, diagnostics and table structure before publishing the output.</remarks>
    public PdfOcrMergeResult RequireAcceptedOcrContent() {
        if (!HasAcceptedOcrContent)
            throw new InvalidOperationException("No OCR words passed recognition and confidence filtering. Review the image, provider and recognition settings before exporting.");
        return this;
    }
    /// <summary>OCR merge reports in requested page order.</summary>
    public IReadOnlyList<PdfOcrPageMergeResult> Pages { get; }
    /// <summary>Combined page text separated by blank lines.</summary>
    public string Text => string.Join(Environment.NewLine + Environment.NewLine, Pages.Select(static page => page.Text));
}

/// <summary>Accepted OCR words and evidence for one page.</summary>
public sealed class PdfOcrPageMergeResult {
    internal PdfOcrPageMergeResult(int pageNumber, IReadOnlyList<PdfRecognizedWord> words, int rejectedLowConfidenceCount, int rejectedNativeOverlapCount, IReadOnlyList<string> diagnostics, string text, string? provider = null, string? model = null, string? language = null, IReadOnlyList<PdfOcrWordEvidence>? wordEvidence = null, OfficeIMO.Drawing.OfficeScanProcessingReport? scanProcessing = null, double? recognitionWidth = null, double? recognitionHeight = null, IReadOnlyList<PdfOcrProviderDiagnostic>? providerDiagnostics = null) {
        PageNumber = pageNumber; Words = words; RejectedLowConfidenceCount = rejectedLowConfidenceCount; RejectedNativeOverlapCount = rejectedNativeOverlapCount; Diagnostics = diagnostics; Text = text;
        Provider = provider; Model = model; Language = language;
        ScanProcessing = scanProcessing;
        ProviderDiagnostics = providerDiagnostics ?? Array.Empty<PdfOcrProviderDiagnostic>();
        RecognitionWidth = recognitionWidth; RecognitionHeight = recognitionHeight;
        WordEvidence = wordEvidence ?? Array.AsReadOnly(words.Select(word => new PdfOcrWordEvidence(word, PdfOcrWordDisposition.Accepted)).ToArray());
    }
    /// <summary>One-based page number.</summary>
    public int PageNumber { get; }
    /// <summary>Accepted normalized OCR words.</summary>
    public IReadOnlyList<PdfRecognizedWord> Words { get; }
    /// <summary>Accepted and rejected words with valid geometry, in provider order, for review before publication.</summary>
    public IReadOnlyList<PdfOcrWordEvidence> WordEvidence { get; }
    /// <summary>Words rejected below confidence threshold.</summary>
    public int RejectedLowConfidenceCount { get; }
    /// <summary>Words rejected because native PDF text already covers the region.</summary>
    public int RejectedNativeOverlapCount { get; }
    /// <summary>Rendering, provider, and normalization diagnostics.</summary>
    public IReadOnlyList<string> Diagnostics { get; }
    /// <summary>Immutable provider diagnostics, retaining severity and recoverability through review and publication.</summary>
    public IReadOnlyList<PdfOcrProviderDiagnostic> ProviderDiagnostics { get; }
    /// <summary>Affine scan transformations and their inverse geometry, relative to the image after optional region and perspective preparation.
    /// Use each word's Geometry for original-page coordinates. Null means affine cleanup was disabled or retained its input after a reported limit.</summary>
    public OfficeIMO.Drawing.OfficeScanProcessingReport? ScanProcessing { get; }
    internal double? RecognitionWidth { get; }
    internal double? RecognitionHeight { get; }
    /// <summary>Native and accepted OCR text in approximate visual order.</summary>
    public string Text { get; }
    /// <summary>OCR provider identifier reported for this page, when available.</summary>
    public string? Provider { get; }
    /// <summary>OCR model or trained-data identifier reported for this page, when available.</summary>
    public string? Model { get; }
    /// <summary>Detected or requested OCR language reported for this page, when available.</summary>
    public string? Language { get; }

    internal PdfOcrPageMergeResult WithCanonicalText(string text, int maximumCharacters, string? diagnostic = null) {
        Guard.NotNull(text, nameof(text));
        if (text.Length > maximumCharacters) {
            throw PdfReadLimit.Exceeded(nameof(PdfOcrMergeOptions.MaxMergedTextCharactersPerPage), maximumCharacters, text.Length);
        }
        return new PdfOcrPageMergeResult(
            PageNumber,
            Words,
            RejectedLowConfidenceCount,
            RejectedNativeOverlapCount,
            diagnostic == null ? Diagnostics : Diagnostics.Concat(new[] { diagnostic }).ToArray(),
            text,
            Provider,
            Model,
            Language,
            WordEvidence, ScanProcessing, RecognitionWidth, RecognitionHeight, ProviderDiagnostics);
    }
}

/// <summary>OCR word normalized to top-left visual PDF-point coordinates after crop and page rotation.</summary>
public sealed class PdfRecognizedWord {
    internal PdfRecognizedWord(
        string text,
        double x,
        double y,
        double width,
        double height,
        double confidence,
        int providerSequence,
        string? blockId = null,
        string? paragraphId = null,
        string? lineId = null,
        PdfSelectionQuad? geometry = null,
        PdfLogicalVisualBounds? recognitionBounds = null) {
        Text = text; X = x; Y = y; Width = width; Height = height; Confidence = confidence; ProviderSequence = providerSequence;
        BlockId = blockId; ParagraphId = paragraphId; LineId = lineId;
        Geometry = geometry ?? new PdfSelectionQuad(new PdfSelectionPoint(x, y), new PdfSelectionPoint(x + width, y),
            new PdfSelectionPoint(x + width, y + height), new PdfSelectionPoint(x, y + height));
        RecognitionBounds = recognitionBounds;
        ReadingBounds = recognitionBounds ?? new PdfLogicalVisualBounds(x, y, x + width, y + height);
    }
    /// <summary>Recognized text.</summary>
    public string Text { get; }
    /// <summary>Left coordinate in visual PDF points.</summary>
    public double X { get; }
    /// <summary>Top coordinate in visual PDF points.</summary>
    public double Y { get; }
    /// <summary>Width in PDF points.</summary>
    public double Width { get; }
    /// <summary>Height in PDF points.</summary>
    public double Height { get; }
    /// <summary>Four-corner geometry in the original page, preserving deskew and orientation transforms.</summary>
    public PdfSelectionQuad Geometry { get; }
    /// <summary>Provider confidence.</summary>
    public double Confidence { get; }
    /// <summary>Provider block identifier, when available.</summary>
    public string? BlockId { get; }
    /// <summary>Provider paragraph identifier, when available.</summary>
    public string? ParagraphId { get; }
    /// <summary>Provider line identifier, when available.</summary>
    public string? LineId { get; }
    /// <summary>Original logical position in the provider response.</summary>
    internal int ProviderSequence { get; }
    // Recognition geometry stays in the provider's upright coordinate frame for line inference.
    internal PdfLogicalVisualBounds? RecognitionBounds { get; }
    internal PdfLogicalVisualBounds ReadingBounds { get; }
    // Clockwise quarter turns of the text in its upright box: 1 runs down the page, 3 up. Geometry has its baseline already.
    internal int Turn { get; init; }
}
