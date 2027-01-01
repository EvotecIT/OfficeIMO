namespace OfficeIMO.Pdf;

/// <summary>Semantic classifications produced by a PDF understanding pipeline.</summary>
public enum PdfUnderstandingSemanticKind {
    /// <summary>Ordinary paragraph or body region.</summary>
    Paragraph,
    /// <summary>Heading-like region.</summary>
    Heading,
    /// <summary>List-item-like region.</summary>
    ListItem,
    /// <summary>Repeated or page-edge header region.</summary>
    Header,
    /// <summary>Repeated or page-edge footer region.</summary>
    Footer,
    /// <summary>Caption-like region.</summary>
    Caption,
    /// <summary>Footnote-like region near the bottom of a page.</summary>
    Footnote,
    /// <summary>Table-like region.</summary>
    Table,
    /// <summary>Region not classified by the active strategy.</summary>
    Unknown
}

/// <summary>Page and option context shared by understanding stages.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfUnderstandingPageContext {
    private readonly PdfUnderstandingWorkBudget _workBudget;
    // Reading table borders is optional, so it never uses up the budget the rest of the page needs.
    private readonly PdfUnderstandingWorkBudget _borderBudget;
    private PdfUnderstandingWorkBudget _activeBudget;

    internal PdfUnderstandingPageContext(PdfReadPage page, int pageNumber, PdfTextLayoutOptions options,
        int maxTextCharactersPerPage, int maxWordsPerPage,
        long maxWorkUnitsPerPage = 10_000_000,
        CancellationToken cancellationToken = default) {
        Page = page;
        PageNumber = pageNumber;
        LayoutOptions = options;
        (double width, double height) = page.GetPageSizeInPoints();
        Width = width;
        Height = height;
        MaxTextCharactersPerPage = maxTextCharactersPerPage;
        MaxWordsPerPage = maxWordsPerPage;
        _workBudget = _activeBudget = new PdfUnderstandingWorkBudget(maxWorkUnitsPerPage, cancellationToken);
        _borderBudget = new PdfUnderstandingWorkBudget(maxWorkUnitsPerPage, cancellationToken);
    }

    /// <summary>Parsed source page.</summary>
    public PdfReadPage Page { get; }
    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }
    /// <summary>Page width in page user-space units.</summary>
    public double Width { get; private set; }
    /// <summary>Page height in page user-space units.</summary>
    public double Height { get; private set; }
    /// <summary>Layout options supplied to the pipeline.</summary>
    public PdfTextLayoutOptions LayoutOptions { get; }
    /// <summary>Maximum decoded text characters accepted for this page.</summary>
    public int MaxTextCharactersPerPage { get; }
    /// <summary>Maximum word artifacts accepted for this page.</summary>
    public int MaxWordsPerPage { get; }
    /// <summary>Maximum table candidates accepted for this page.</summary>
    public int MaxTableCandidatesPerPage { get; internal set; } = 1_024;
    internal bool InferTableHeaderFromColumnTypes { get; set; } = true;
    /// <summary>Maximum viable image-caption association edges retained before deterministic matching.</summary>
    public int MaxImageCaptionCandidatesPerPage { get; internal set; } = 100_000;
    /// <summary>Cancellation token observed by built-in and cooperative custom stages.</summary>
    public CancellationToken CancellationToken => _workBudget.CancellationToken;
    /// <summary>Maximum comparison and traversal work units available to this page.</summary>
    public long MaxWorkUnitsPerPage => _workBudget.Maximum;
    /// <summary>Work units consumed so far by semantic reconstruction for this page.</summary>
    public long WorkUnitsConsumed => _activeBudget.Consumed;
    /// <summary>Charges comparison or traversal work and observes cancellation.</summary>
    public void ConsumeWork(long units = 1) => _activeBudget.Consume(units);
    /// <summary>Throws when semantic reconstruction has been cancelled.</summary>
    public void ThrowIfCancellationRequested() => _workBudget.ThrowIfCancellationRequested();
    private Action<long>? _consumeWorkCallback;
    private Action? _cancellationCheck;
    /// <summary><see cref="ConsumeWork"/> as one delegate for the page, for layout helpers that take a callback.</summary>
    internal Action<long> ConsumeWorkCallback => _consumeWorkCallback ??= units => ConsumeWork(units);
    /// <summary><see cref="ThrowIfCancellationRequested"/> as one delegate for the page.</summary>
    internal Action CancellationCheck => _cancellationCheck ??= ThrowIfCancellationRequested;
    internal void CompleteOperation() {
        _workBudget.CompleteOperation();
        _borderBudget.CompleteOperation();
    }
    /// <summary>
    /// Charges work to the table-border budget until the result is disposed. A charge over that budget throws
    /// <see cref="OfficeLimitExceededException"/>, which the border code catches while <see cref="IsBorderBudgetExhausted"/>
    /// is true: the page then keeps the tables read from its text.
    /// </summary>
    internal BorderBudgetScope UseBorderBudget() => new(this);
    internal bool IsBorderBudgetExhausted => _borderBudget.IsExhausted;
    internal void RestartBorderBudget() => _borderBudget.Restart();
    internal readonly struct BorderBudgetScope : IDisposable {
        private readonly PdfUnderstandingPageContext _context;
        internal BorderBudgetScope(PdfUnderstandingPageContext context) {
            _context = context;
            context._activeBudget = context._borderBudget;
        }
        public void Dispose() => _context._activeBudget = _context._workBudget;
    }
    /// <summary>Set on pages whose tables a tagged structure tree is expected to supply: the painted-border pass is skipped there.</summary>
    internal bool SkipPaintedBorders { get; set; }
    /// <summary>Set when a page draws too few lines for a grid; they can still bound a table without dividers.</summary>
    internal bool DrawsNoGrid { get; set; }
    /// <summary>Set when a page draws more lines and fills than the painted-border pass reads.</summary>
    internal bool SkippedTableBorders { get; set; }
    internal int SkippedBodyLetters { get; set; }
    internal void RewindWork(long consumed) => _workBudget.Rewind(consumed);
    internal PdfUnderstandingReadingFrame? ReadingFrame { get; private set; }
    internal void SetReadingFrame(PdfUnderstandingReadingFrame frame) {
        ReadingFrame = frame;
        Width = frame.Width;
        Height = frame.Height;
    }
    internal (double Width, double Height) GetVisualSize() {
        if (ReadingFrame is not null) return (Width, Height);
        (PdfPageBox box, int rotation, double userUnit) = GetVisualMapping();
        return PdfVisualCoordinateMapper.GetVisualSize(box, rotation, userUnit);
    }
    internal PdfVisualBounds ToVisualBounds(double left, double bottom, double right, double top) {
        if (ReadingFrame is not null) return new PdfVisualBounds(left, Height - top, right, Height - bottom);
        (PdfPageBox box, int rotation, double userUnit) = GetVisualMapping();
        return PdfVisualCoordinateMapper.TransformBounds(box, rotation, left, bottom, right, top, userUnit);
    }
    // Stages map thousands of region bounds; read the page geometry once per page analysis.
    private (PdfPageBox Box, int RotationDegrees, double UserUnit)? _visualMapping;
    private (PdfPageBox Box, int RotationDegrees, double UserUnit) GetVisualMapping() =>
        _visualMapping ??= Page.GetVisualMapping();
    internal bool TryGetImageBounds(PdfImagePlacement placement, out PdfVisualBounds bounds) {
        if (!PdfPageInteractionMap.TryGetVisibleImageBounds(Page, placement, out bounds)) return false;
        if (ReadingFrame is not null) bounds = ReadingFrame.ImageBounds(bounds);
        return true;
    }
    internal IReadOnlyList<PdfTextSpan> DecodedRuns { get; set; } = Array.Empty<PdfTextSpan>();
    internal IReadOnlyList<PdfFontInspectionDiagnostic> TextDecodingDiagnostics { get; set; } = Array.Empty<PdfFontInspectionDiagnostic>();
    internal PdfTextDecodingDiagnosticsBuilder? InspectionTextRecovery { get; set; }
    /// <summary>Table candidates available to page segmentation and later stages.</summary>
    public IReadOnlyList<PdfUnderstandingTableCandidate> TableCandidates { get; internal set; } = Array.Empty<PdfUnderstandingTableCandidate>();
    /// <summary>Image placement invocations available to semantic stages in stable paint order.</summary>
    public IReadOnlyList<PdfImagePlacement> ImagePlacements { get; internal set; } = Array.Empty<PdfImagePlacement>();
}

/// <summary>One decoded word candidate with source-run traceability.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfUnderstandingWord {
    // A long document keeps hundreds of thousands of words, so the optional numbers share the padding of the flags, and
    // words that follow one another refer to one object for the values they have in common.
    private readonly WordStyle _style;
    private readonly double _advance;
    private readonly int _sourceSequence;
    private int _providerLine;
    private readonly bool _hasAdvance, _hasSourceSequence;
    private bool _hasProviderLine;
    // Positioned OCR geometry describes selection boxes, rather than typographic baselines.
    internal bool IsSelectionBox { get; set; }
    /// <summary>The number of the line in which a recognition provider returned this word, or null when it named none.</summary>
    internal int? ProviderLine {
        get => _hasProviderLine ? _providerLine : null;
        set { _providerLine = value.GetValueOrDefault(); _hasProviderLine = value.HasValue; }
    }
    internal bool HasMarkedWordSeparatorBefore { get; set; }
    /// <summary>Creates a positioned word artifact for a custom grouping stage.</summary>
    public PdfUnderstandingWord(string text, double xStart, double xEnd, double baselineY, double fontSize, double rotationDegrees, IReadOnlyList<PdfTextSpan> sourceRuns, double confidence = 1D, IEnumerable<PdfInferenceEvidence>? evidence = null, double? advance = null, PdfLogicalVisualBounds? visualBounds = null, int? sourceSequence = null) {
        Guard.NotNull(text, nameof(text)); Guard.NotNull(sourceRuns, nameof(sourceRuns));
        Text = text; XStart = xStart; XEnd = xEnd; BaselineY = baselineY; SourceRuns = sourceRuns;
        _style = new WordStyle(fontSize, rotationDegrees, PdfInference.Clamp(confidence), PdfInference.Snapshot(evidence), visualBounds);
        _advance = advance.GetValueOrDefault(); _hasAdvance = advance.HasValue; _sourceSequence = sourceSequence.GetValueOrDefault(); _hasSourceSequence = sourceSequence.HasValue;
    }

    internal PdfUnderstandingWord(string text, double xStart, double xEnd, double baselineY, IReadOnlyList<PdfTextSpan> sourceRuns, WordStyle style, double advance, int? sourceSequence) {
        Text = text; XStart = xStart; XEnd = xEnd; BaselineY = baselineY; SourceRuns = sourceRuns; _style = style;
        _advance = advance; _hasAdvance = true; _sourceSequence = sourceSequence.GetValueOrDefault(); _hasSourceSequence = sourceSequence.HasValue;
    }

    internal WordStyle Style => _style;

    /// <summary>What the words of one piece of text have in common.</summary>
    internal sealed class WordStyle(double fontSize, double rotationDegrees, double confidence, IReadOnlyList<PdfInferenceEvidence> evidence, PdfLogicalVisualBounds? visualBounds) {
        private WordStyle? _joined;
        private bool _isJoined;
        internal double FontSize => fontSize;
        internal double RotationDegrees => rotationDegrees;
        internal double Confidence => confidence;
        internal IReadOnlyList<PdfInferenceEvidence> Evidence => evidence;
        internal PdfLogicalVisualBounds? VisualBounds => visualBounds;

        internal bool Matches(double size, double rotation, double certainty, IReadOnlyList<PdfInferenceEvidence> reasons) =>
            visualBounds is null && ReferenceEquals(evidence, reasons) &&
            BitConverter.DoubleToInt64Bits(fontSize) == BitConverter.DoubleToInt64Bits(size) &&
            BitConverter.DoubleToInt64Bits(rotationDegrees) == BitConverter.DoubleToInt64Bits(rotation) &&
            BitConverter.DoubleToInt64Bits(confidence) == BitConverter.DoubleToInt64Bits(certainty);

        /// <summary>The style of a word of this style after another piece of text was joined to it.</summary>
        internal WordStyle Join(IReadOnlyList<PdfInferenceEvidence> reasons) {
            if (_joined is not null) return _joined;
            var joined = new WordStyle(fontSize, rotationDegrees, Math.Min(confidence, 0.95D), PdfInference.Snapshot(evidence.Concat(reasons)), null) { _isJoined = true };
            // Only the first join is kept: a word of many pieces would otherwise hold the growing reasons of each step.
            if (!_isJoined) _joined = joined;
            return joined;
        }
    }
    /// <summary>Decoded word text.</summary>
    public string Text { get; private set; }
    internal void ShareText(PdfTextSpan.SharedData shared) => Text = shared.Share(Text);
    /// <summary>Left bound in page user-space units.</summary>
    public double XStart { get; }
    /// <summary>Right bound in page user-space units.</summary>
    public double XEnd { get; }
    /// <summary>Baseline Y in page user-space units.</summary>
    public double BaselineY { get; }
    /// <summary>Representative font size.</summary>
    public double FontSize => _style.FontSize;
    /// <summary>Baseline rotation in degrees.</summary>
    public double RotationDegrees => _style.RotationDegrees;
    /// <summary>Distance occupied along the baseline, including vertical and rotated baselines, when known.</summary>
    public double? Advance => _hasAdvance ? _advance : null;
    /// <summary>Direct top-left visual bounds, when supplied by a positioned source such as OCR.</summary>
    public PdfLogicalVisualBounds? VisualBounds => _style.VisualBounds;
    /// <summary>Original zero-based source order, when supplied by the decoder or positioned provider.</summary>
    public int? SourceSequence => _hasSourceSequence ? _sourceSequence : null;
    /// <summary>Decoded source runs that produced this word.</summary>
    public IReadOnlyList<PdfTextSpan> SourceRuns { get; }
    /// <summary>Normalized grouping confidence from 0 to 1.</summary>
    public double Confidence => _style.Confidence;
    /// <summary>Evidence supporting this word grouping.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence => _style.Evidence;
}

/// <summary>One grouped text line.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfUnderstandingLine {
    /// <summary>Creates a line from words in local reading order.</summary>
    public PdfUnderstandingLine(IReadOnlyList<PdfUnderstandingWord> words, double? confidence = null, IEnumerable<PdfInferenceEvidence>? evidence = null)
        : this(words, JoinWords(words), confidence, evidence) {
    }

    internal PdfUnderstandingLine(
        IReadOnlyList<PdfUnderstandingWord> words,
        string text,
        double? confidence,
        IEnumerable<PdfInferenceEvidence>? evidence,
        PdfLogicalContentSourceKind sourceKind = PdfLogicalContentSourceKind.Native,
        int? sourceSequence = null,
        string? blockId = null,
        string? paragraphId = null,
        string? lineId = null,
        PdfLogicalVisualBounds? visualBounds = null) {
        Guard.NotNull(words, nameof(words));
        Guard.NotNull(text, nameof(text));
        if (words.Count == 0) throw new ArgumentException("A line requires at least one word.", nameof(words));
        Words = words;
        Text = text;
        PdfDoubleAggregate xStart = default, xEnd = default, baseline = default, fontSize = default, rotation = default, wordConfidence = default;
        for (int index = 0; index < words.Count; index++) {
            PdfUnderstandingWord word = words[index];
            xStart.Add(word.XStart);
            xEnd.Add(word.XEnd);
            baseline.Add(word.BaselineY);
            fontSize.Add(word.FontSize);
            rotation.Add(word.RotationDegrees);
            if (confidence is null) wordConfidence.Add(word.Confidence);
        }
        XStart = xStart.Minimum;
        XEnd = xEnd.Maximum;
        BaselineY = baseline.Average;
        FontSize = fontSize.Maximum;
        RotationDegrees = rotation.Average;
        Confidence = PdfInference.Clamp(confidence ?? wordConfidence.Average);
        Evidence = PdfInference.SharedSnapshot(evidence);
        SourceKind = sourceKind;
        SourceSequence = sourceSequence;
        BlockId = blockId;
        ParagraphId = paragraphId;
        LineId = lineId;
        VisualBounds = visualBounds;
    }

    private static string JoinWords(IReadOnlyList<PdfUnderstandingWord> words) {
        Guard.NotNull(words, nameof(words));
        return string.Join(" ", words.Select(static word => word.Text));
    }
    /// <summary>Words in line order.</summary>
    public IReadOnlyList<PdfUnderstandingWord> Words { get; }
    /// <summary>Normalized line text.</summary>
    public string Text { get; private set; }
    internal void Share(PdfTextSpan.SharedData shared) {
        Text = shared.Share(Text);
        Evidence = shared.Share(Evidence);
    }
    /// <summary>Left bound.</summary>
    public double XStart { get; }
    /// <summary>Right bound.</summary>
    public double XEnd { get; }
    /// <summary>Representative baseline.</summary>
    public double BaselineY { get; }
    /// <summary>Largest font size in the line.</summary>
    public double FontSize { get; }
    /// <summary>Representative baseline rotation.</summary>
    public double RotationDegrees { get; }
    /// <summary>Normalized line-grouping confidence from 0 to 1.</summary>
    public double Confidence { get; }
    /// <summary>Evidence supporting this line grouping.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; private set; }
    /// <summary>Whether the line came from native PDF text or accepted OCR geometry.</summary>
    public PdfLogicalContentSourceKind SourceKind { get; }
    /// <summary>Original source reading position, when supplied.</summary>
    public int? SourceSequence { get; }
    /// <summary>Provider block identifier, when supplied.</summary>
    public string? BlockId { get; }
    /// <summary>Provider paragraph identifier, when supplied.</summary>
    public string? ParagraphId { get; }
    /// <summary>Provider line identifier, when supplied.</summary>
    public string? LineId { get; }
    /// <summary>Direct top-left visual bounds, when supplied.</summary>
    public PdfLogicalVisualBounds? VisualBounds { get; }
}

/// <summary>One page-segmentation region containing related lines.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfUnderstandingRegion {
    /// <summary>Creates a segmented region from lines in local reading order.</summary>
    public PdfUnderstandingRegion(IReadOnlyList<PdfUnderstandingLine> lines, double? confidence = null, IEnumerable<PdfInferenceEvidence>? evidence = null) {
        Guard.NotNull(lines, nameof(lines));
        if (lines.Count == 0) throw new ArgumentException("A region requires at least one line.", nameof(lines));
        Lines = lines;
        PdfDoubleAggregate xStart = default, xEnd = default, baseline = default, lineConfidence = default;
        for (int index = 0; index < lines.Count; index++) {
            PdfUnderstandingLine line = lines[index];
            xStart.Add(line.XStart);
            xEnd.Add(line.XEnd);
            baseline.Add(line.BaselineY);
            if (confidence is null) lineConfidence.Add(line.Confidence);
        }
        Text = lines.Count == 1 ? lines[0].Text : string.Join(" ", lines.Select(static line => line.Text));
        XStart = xStart.Minimum;
        XEnd = xEnd.Maximum;
        YTop = baseline.Maximum;
        YBottom = baseline.Minimum;
        Confidence = PdfInference.Clamp(confidence ?? lineConfidence.Average);
        Evidence = PdfInference.SharedSnapshot(evidence);
    }
    /// <summary>The turned text block the region is a part of. Its regions are ordered along the block and stay together on the page.</summary>
    internal object? TurnedBlock { get; set; }
    /// <summary>Lines in local region order.</summary>
    public IReadOnlyList<PdfUnderstandingLine> Lines { get; }
    /// <summary>Normalized region text.</summary>
    public string Text { get; private set; }
    internal void Share(PdfTextSpan.SharedData shared) {
        if (Lines.Count == 1) Text = shared.Share(Text);
        Evidence = shared.Share(Evidence);
    }
    /// <summary>Left bound.</summary>
    public double XStart { get; }
    /// <summary>Right bound.</summary>
    public double XEnd { get; }
    /// <summary>Top baseline.</summary>
    public double YTop { get; }
    /// <summary>Bottom baseline.</summary>
    public double YBottom { get; }
    /// <summary>Normalized segmentation confidence from 0 to 1.</summary>
    public double Confidence { get; }
    /// <summary>Evidence supporting this region segmentation.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; private set; }
}

/// <summary>Semantic classification of one ordered region.</summary>
public sealed class PdfUnderstandingSemanticElement {
    /// <summary>Creates a semantic classification for a region.</summary>
    public PdfUnderstandingSemanticElement(PdfUnderstandingRegion region, PdfUnderstandingSemanticKind kind, double confidence = 0.5D, IEnumerable<PdfInferenceEvidence>? evidence = null, int? level = null) { Guard.NotNull(region, nameof(region)); if (level <= 0) throw new ArgumentOutOfRangeException(nameof(level)); Region = region; Kind = kind; Confidence = PdfInference.Clamp(confidence); Evidence = PdfInference.Snapshot(evidence); Level = level; }
    /// <summary>Classified region.</summary>
    public PdfUnderstandingRegion Region { get; }
    /// <summary>Semantic kind selected by the active stage.</summary>
    public PdfUnderstandingSemanticKind Kind { get; }
    /// <summary>Normalized classification confidence from 0 to 1.</summary>
    public double Confidence { get; }
    /// <summary>Evidence supporting the semantic classification.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; }
    /// <summary>Best-evidence hierarchy level for headings or list items, when known.</summary>
    public int? Level { get; }
    /// <summary>The tagged paragraph that owns the region; regions of one paragraph share the number.</summary>
    internal int? TaggedParagraph { get; set; }
}

/// <summary>One positioned image region with an optional associated caption.</summary>
public sealed class PdfUnderstandingImageRegion {
    /// <summary>Creates an image region for a custom detection stage.</summary>
    public PdfUnderstandingImageRegion(
        PdfImagePlacement placement,
        PdfUnderstandingSemanticElement? caption = null,
        double confidence = 0.5D,
        IEnumerable<PdfInferenceEvidence>? evidence = null,
        bool isFigure = false,
        string? altText = null) {
        Guard.NotNull(placement, nameof(placement));
        if (caption is not null && caption.Kind != PdfUnderstandingSemanticKind.Caption) {
            throw new ArgumentException("An associated image caption must have Caption semantics.", nameof(caption));
        }
        Placement = placement;
        Caption = caption;
        IsFigure = isFigure || caption is not null;
        AltText = string.IsNullOrWhiteSpace(altText) ? null : altText;
        Confidence = PdfInference.Clamp(confidence);
        Evidence = PdfInference.Snapshot(evidence);
    }

    /// <summary>Source image placement represented by this region.</summary>
    public PdfImagePlacement Placement { get; }

    /// <summary>Caption associated by structural or geometric evidence, when available.</summary>
    public PdfUnderstandingSemanticElement? Caption { get; }

    /// <summary>True when a caption association or tagged-PDF Figure role establishes a figure.</summary>
    public bool IsFigure { get; }

    /// <summary>Tagged-PDF alternate text for the figure, when present.</summary>
    public string? AltText { get; }

    /// <summary>Normalized image-region and association confidence from 0 to 1.</summary>
    public double Confidence { get; }

    /// <summary>Stable evidence supporting the image region and optional caption association.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; }
}

/// <summary>Trace record proving which stage implementation produced an artifact set.</summary>
public sealed class PdfUnderstandingStageTrace {
    internal PdfUnderstandingStageTrace(string stage, Type providerType, int inputCount, int outputCount) { Stage = stage; ProviderType = providerType; InputCount = inputCount; OutputCount = outputCount; }
    /// <summary>Stable stage name.</summary>
    public string Stage { get; }
    /// <summary>Concrete provider type.</summary>
    public Type ProviderType { get; }
    /// <summary>Input artifact count.</summary>
    public int InputCount { get; }
    /// <summary>Output artifact count.</summary>
    public int OutputCount { get; }
    /// <summary>On the table-detection stage: the page draws too many lines to look for table borders.</summary>
    internal bool SkippedTableBorders { get; init; }
    /// <summary>On the glyph-decoding stage: letters left out as artifacts although they stand among the text of the page.</summary>
    internal int SkippedBodyLetters { get; init; }
}

/// <summary>All intermediate and final artifacts for one page.</summary>
public sealed class PdfUnderstandingPageResult {
    private readonly Action? _completeOperation;

    internal PdfUnderstandingPageResult(
        int pageNumber,
        IReadOnlyList<PdfTextSpan> runs,
        IReadOnlyList<PdfUnderstandingWord> words,
        IReadOnlyList<PdfUnderstandingLine> lines,
        IReadOnlyList<PdfUnderstandingRegion> regions,
        IReadOnlyList<PdfUnderstandingRegion> readingOrder,
        IReadOnlyList<PdfReadingOrderEvidence> readingOrderEvidence,
        IReadOnlyList<PdfUnderstandingSemanticElement> elements,
        IReadOnlyList<PdfUnderstandingStageTrace> trace,
        Action<long>? consumeWork = null,
        Action? cancellationCheck = null,
        Action? completeOperation = null,
        IReadOnlyList<PdfUnderstandingLine>? logicalProjectionLines = null,
        bool restrictLogicalProjectionToReadingOrder = false,
        IReadOnlyList<PdfUnderstandingTableCandidate>? tableCandidates = null,
        IReadOnlyList<PdfImagePlacement>? imagePlacements = null,
        IReadOnlyList<PdfUnderstandingImageRegion>? imageRegions = null,
        long maxWorkUnitsPerPage = 10_000_000,
        IReadOnlyList<PdfTaggedListItemSource>? taggedListItems = null,
        IReadOnlyList<PdfFontInspectionDiagnostic>? textDecodingDiagnostics = null,
        IReadOnlyList<PdfContentsEntrySource>? contentsEntries = null) {
        PageNumber = pageNumber;
        DecodedRuns = runs;
        Words = words;
        Lines = lines;
        Regions = regions;
        ReadingOrder = readingOrder;
        ReadingOrderEvidence = readingOrderEvidence;
        Elements = elements;
        Trace = trace;
        TableCandidates = tableCandidates ?? Array.Empty<PdfUnderstandingTableCandidate>();
        ImagePlacements = imagePlacements ?? Array.Empty<PdfImagePlacement>();
        ImageRegions = imageRegions ?? Array.Empty<PdfUnderstandingImageRegion>();
        MaxWorkUnitsPerPage = maxWorkUnitsPerPage;
        TaggedListItems = taggedListItems ?? Array.Empty<PdfTaggedListItemSource>();
        ContentsEntries = contentsEntries ?? Array.Empty<PdfContentsEntrySource>();
        TextDecodingDiagnostics = textDecodingDiagnostics ?? Array.Empty<PdfFontInspectionDiagnostic>();
        LogicalProjectionLines = logicalProjectionLines ?? CollectLogicalProjectionLines(readingOrder);
        RestrictLogicalProjectionToReadingOrder = restrictLogicalProjectionToReadingOrder;
        ConsumeWork = consumeWork;
        CancellationCheck = cancellationCheck;
        _completeOperation = completeOperation;
    }
    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }
    /// <summary>Decoded text runs.</summary>
    public IReadOnlyList<PdfTextSpan> DecodedRuns { get; }
    /// <summary>Grouped words.</summary>
    public IReadOnlyList<PdfUnderstandingWord> Words { get; }
    /// <summary>Grouped lines.</summary>
    public IReadOnlyList<PdfUnderstandingLine> Lines { get; }
    /// <summary>Page-segmentation regions.</summary>
    public IReadOnlyList<PdfUnderstandingRegion> Regions { get; }
    /// <summary>Regions in inferred reading order.</summary>
    public IReadOnlyList<PdfUnderstandingRegion> ReadingOrder { get; }
    /// <summary>Confidence and evidence for every inferred reading-order position.</summary>
    public IReadOnlyList<PdfReadingOrderEvidence> ReadingOrderEvidence { get; }
    /// <summary>Semantically classified ordered regions.</summary>
    public IReadOnlyList<PdfUnderstandingSemanticElement> Elements { get; }
    /// <summary>Tables recovered before general page segmentation.</summary>
    public IReadOnlyList<PdfUnderstandingTableCandidate> TableCandidates { get; }
    /// <summary>Image placement invocations recovered once for semantic analysis and logical projection.</summary>
    public IReadOnlyList<PdfImagePlacement> ImagePlacements { get; }
    /// <summary>Positioned image regions and their evidence-backed caption associations.</summary>
    public IReadOnlyList<PdfUnderstandingImageRegion> ImageRegions { get; }
    /// <summary>Stage execution trace.</summary>
    public IReadOnlyList<PdfUnderstandingStageTrace> Trace { get; }
    /// <summary>Tagged tables on this page whose structure was not used; geometric detection reads the page instead.</summary>
    public IReadOnlyList<PdfTaggedTableDiagnostic> TaggedTableDiagnostics { get; internal set; } = Array.Empty<PdfTaggedTableDiagnostic>();
    /// <summary>Words of the whole document that tell what a hyphen at a line end means; null when no line ends with one.</summary>
    internal PdfLineBreakWords? LineBreakWords { get; set; }
    internal Action<long>? ConsumeWork { get; }
    internal Action? CancellationCheck { get; }
    internal IReadOnlyList<PdfFontInspectionDiagnostic> TextDecodingDiagnostics { get; }
    internal long MaxWorkUnitsPerPage { get; }
    /// <summary>Tagged list membership over canonical source runs, independent of paragraph and heading classification.</summary>
    internal IReadOnlyList<PdfTaggedListItemSource> TaggedListItems { get; }
    /// <summary>Tagged footnotes whose mark or body is on this page.</summary>
    internal IReadOnlyList<PdfTaggedNoteSource> TaggedNotes { get; set; } = Array.Empty<PdfTaggedNoteSource>();
    /// <summary>Contents entries recognised from TOC/TOCI structure or from the contents-line pattern.</summary>
    internal IReadOnlyList<PdfContentsEntrySource> ContentsEntries { get; }
    /// <summary>Pre-enrichment line sequence retained by caller-supplied structural stages for logical projection.</summary>
    internal IReadOnlyList<PdfUnderstandingLine> LogicalProjectionLines { get; }
    /// <summary>Whether caller-supplied structural stages make the retained sequence an extraction boundary.</summary>
    internal bool RestrictLogicalProjectionToReadingOrder { get; }
    internal void CompleteOperation() => _completeOperation?.Invoke();

    /// <summary>
    /// On a page analysed without the painted-border pass: analyses its tables again with it, from the same text runs
    /// and lines, as if the first analysis had included it.
    /// </summary>
    internal Func<PdfUnderstandingPageResult>? RedoWithPaintedBorders { get; set; }

    /// <summary>
    /// On a page analysed without table detection: segments it again, from the same text runs and lines, with the given
    /// tables (its tagged ones) as its table candidates. Null when detection finds a table in the text outside them.
    /// </summary>
    internal Func<IReadOnlyList<PdfUnderstandingTableCandidate>, PdfUnderstandingPageResult?>? WithTablesFromTags { get; set; }

    internal PdfUnderstandingPageResult WithAdditionalTableCandidates(
        IReadOnlyList<PdfUnderstandingTableCandidate> candidates) {
        if (candidates.Count == 0) return this;
        return new PdfUnderstandingPageResult(
            PageNumber,
            DecodedRuns,
            Words,
            Lines,
            Regions,
            ReadingOrder,
            ReadingOrderEvidence,
            Elements,
            Trace,
            ConsumeWork,
            CancellationCheck,
            _completeOperation,
            LogicalProjectionLines,
            RestrictLogicalProjectionToReadingOrder,
            TableCandidates.Concat(candidates).ToArray(),
            ImagePlacements,
            ImageRegions,
            MaxWorkUnitsPerPage,
            TaggedListItems, TextDecodingDiagnostics, ContentsEntries) { TaggedTableDiagnostics = TaggedTableDiagnostics, TaggedNotes = TaggedNotes, LineBreakWords = LineBreakWords };
    }

    private static IReadOnlyList<PdfUnderstandingLine> CollectLogicalProjectionLines(
        IReadOnlyList<PdfUnderstandingRegion> readingOrder) {
        var result = new List<PdfUnderstandingLine>();
        var seen = new HashSet<PdfUnderstandingLine>();
        for (int regionIndex = 0; regionIndex < readingOrder.Count; regionIndex++) {
            IReadOnlyList<PdfUnderstandingLine> lines = readingOrder[regionIndex].Lines;
            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                if (seen.Add(lines[lineIndex])) result.Add(lines[lineIndex]);
            }
        }
        return result.Count == 0 ? Array.Empty<PdfUnderstandingLine>() : result.AsReadOnly();
    }

    internal static PdfUnderstandingPageResult Empty(int pageNumber) => new PdfUnderstandingPageResult(
        pageNumber,
        Array.Empty<PdfTextSpan>(),
        Array.Empty<PdfUnderstandingWord>(),
        Array.Empty<PdfUnderstandingLine>(),
        Array.Empty<PdfUnderstandingRegion>(),
        Array.Empty<PdfUnderstandingRegion>(),
        Array.Empty<PdfReadingOrderEvidence>(),
        Array.Empty<PdfUnderstandingSemanticElement>(),
        Array.Empty<PdfUnderstandingStageTrace>());
}

/// <summary>Decodes page glyph/text content into positioned runs.</summary>
public interface IPdfGlyphDecodingStage {
    /// <summary>Decodes the page into positioned text runs.</summary>
    IReadOnlyList<PdfTextSpan> Decode(PdfUnderstandingPageContext context);
}
/// <summary>Groups decoded runs into words.</summary>
public interface IPdfWordGroupingStage {
    /// <summary>Groups decoded runs into word artifacts.</summary>
    IReadOnlyList<PdfUnderstandingWord> GroupWords(PdfUnderstandingPageContext context, IReadOnlyList<PdfTextSpan> runs);
}
/// <summary>Groups words into lines.</summary>
public interface IPdfLineGroupingStage {
    /// <summary>Groups words into line artifacts.</summary>
    IReadOnlyList<PdfUnderstandingLine> GroupLines(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingWord> words);
}
/// <summary>Detects table candidates before general page segmentation.</summary>
public interface IPdfTableDetectionStage {
    /// <summary>Returns table candidates and the source lines owned by each table.</summary>
    IReadOnlyList<PdfUnderstandingTableCandidate> DetectTables(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines);
}
/// <summary>Segments page lines into regions.</summary>
public interface IPdfPageSegmentationStage {
    /// <summary>Segments lines into page regions.</summary>
    IReadOnlyList<PdfUnderstandingRegion> Segment(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines);
}
/// <summary>Orders page regions for reading.</summary>
public interface IPdfReadingOrderStage {
    /// <summary>Returns the regions in inferred reading order.</summary>
    IReadOnlyList<PdfUnderstandingRegion> Order(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingRegion> regions);
}
/// <summary>Classifies ordered regions semantically.</summary>
public interface IPdfSemanticClassificationStage {
    /// <summary>Classifies the ordered regions.</summary>
    IReadOnlyList<PdfUnderstandingSemanticElement> Classify(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingRegion> orderedRegions);
}
/// <summary>Detects positioned image regions and associates classified captions.</summary>
public interface IPdfImageRegionDetectionStage {
    /// <summary>Returns one region per image placement invocation with an optional caption association.</summary>
    IReadOnlyList<PdfUnderstandingImageRegion> Detect(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingSemanticElement> semanticElements);
}
