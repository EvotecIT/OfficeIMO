using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// A piece of text extracted from a PDF page with basic font and position info.
/// Coordinates are in the page's native user-space units as emitted by content stream Tm/Td.
/// </summary>
public sealed partial class PdfTextSpan {
    /// <summary>Text content of the span.</summary>
    public string Text { get; private set; }
    /// <summary>Immutable evidence describing the mapping used for this native text run.</summary>
    public PdfTextDecodingEvidence DecodingEvidence { get; private set; } = PdfTextDecodingEvidence.Unknown;
    internal void SetDecodingEvidence(PdfTextDecodingEvidence evidence) => DecodingEvidence = evidence;
    /// <summary>Font resource name from the page resources (e.g., F1).</summary>
    public string FontResource => _style.FontResource;
    /// <summary>PDF base font name resolved from the active resource dictionary, when available.</summary>
    public string? BaseFont => _style.BaseFont;
    /// <summary>Font descriptor weight from 1 through 1000, when declared by the PDF.</summary>
    public int? FontWeight => _style.FontWeight;
    /// <summary>Raw PDF font descriptor flags, when declared by the PDF.</summary>
    public int? FontDescriptorFlags => _style.FontDescriptorFlags;
    /// <summary>True when declared weight or legacy font-name evidence identifies a bold face.</summary>
    public bool Bold => PdfFontStyleEvidence.IsBold(BaseFont, FontWeight);
    /// <summary>True when descriptor flags or legacy font-name evidence identifies an italic face.</summary>
    public bool Italic => PdfFontStyleEvidence.IsItalic(BaseFont, FontDescriptorFlags);
    /// <summary>Font size in points.</summary>
    public double FontSize { get; private set; }
    /// <summary>X position (points) in page user space.</summary>
    public double X { get; private set; }
    /// <summary>Y position (points) in page user space.</summary>
    public double Y { get; private set; }
    /// <summary>Advance width in user space for this span (includes spacing and hscale).</summary>
    public double Advance { get; private set; }
    // Replacement layout, outline-stroke and logical-drawing evidence, rotation, embedded line breaks and a
    // translation other than the span origin are set on few spans, so they live in a side object that most
    // spans never allocate.
    private sealed class RareState {
        internal double? LogicalLayoutAdvance;
        internal (double Across, double Along)? LogicalLayoutBaselineOffset;
        internal double VisibleStrokePadding;
        internal (OfficeColor Color, double Width, IReadOnlyList<double>? DashPattern, double DashOffset, OfficeStrokeLineCap Cap, OfficeStrokeLineJoin Join, double MiterLimit)? OutlineStroke;
        internal string? SourceActualText;
        internal string? LogicalDrawingText;
        internal IReadOnlyList<string>? LogicalGlyphTexts;
        internal IReadOnlyList<int>? VisualGlyphLengths;
        internal PdfPartlyMappedText? PartlyMappedText;
        internal double[]? LeadingTrimmedCharacterBoundaries;
        internal double RotationDegrees;
        internal PdfVerticalColumn? VerticalColumn;
        internal IReadOnlyList<int>? EmbeddedLineBreakCounts;
        // Set when the text-to-page translation is not the span origin, such as for raised or offset text.
        internal bool HasTransformOrigin;
        internal double TransformOriginX;
        internal double TransformOriginY;
        internal double CharacterAdvanceDirection;

        internal RareState Clone() => (RareState)MemberwiseClone();
    }

    private RareState? _rare;
    private RareState Rare => _rare ??= new RareState();

    // Boolean evidence shares one field instead of a padded byte each. A few flags are marked on spans other
    // threads may already read, so writes update the field atomically.
    private int _flags;
    private const int VisibleFlag = 1 << 0;
    private const int LogicalLeadingSpaceFlag = 1 << 1;
    private const int LogicalTrailingSpaceFlag = 1 << 2;
    private const int UnresolvedPaintFlag = 1 << 3;
    private const int AdditionalVisiblePaintFlag = 1 << 4;
    private const int CanRestampFlag = 1 << 5;
    private const int CanScaleAggregateAdvanceFlag = 1 << 6;
    private const int TextToPageTransformFlag = 1 << 7;
    private const int ActualTextFlag = 1 << 8;
    private const int ExactActualTextGlyphMappingFlag = 1 << 9;
    private const int Type3FontFlag = 1 << 10;
    private const int GlyphSequenceLeftToRightFlag = 1 << 11;
    private const int PaintedGlyphProjectionFlag = 1 << 12;
    private const int UnusedWordSpacingFlag = 1 << 13;
    private const int ArtifactContentFlag = 1 << 14;
    private const int CompleteTextProjectionSuppressedFlag = 1 << 15;
    private const int MarkedContentIdFlag = 1 << 16;
    private const int ScannedPageTextFlag = 1 << 17;
    private const int ForwardAdvanceFlag = 1 << 18;
    private const int BackwardAdvanceFlag = 1 << 19;
    private const int OtherAdvanceDirectionFlag = 1 << 20;

    private bool HasFlag(int flag) => (_flags & flag) != 0;

    private void SetFlag(int flag, bool value) {
        int current, updated;
        do {
            current = _flags;
            updated = value ? current | flag : current & ~flag;
            if (updated == current) return;
        } while (Interlocked.CompareExchange(ref _flags, updated, current) != current);
    }

    private double? StoredLogicalLayoutAdvance {
        get => _rare?.LogicalLayoutAdvance;
        set { if (value.HasValue || _rare != null) Rare.LogicalLayoutAdvance = value; }
    }

    private (double Across, double Along)? StoredLogicalLayoutBaselineOffset {
        get => _rare?.LogicalLayoutBaselineOffset;
        set { if (value.HasValue || _rare != null) Rare.LogicalLayoutBaselineOffset = value; }
    }
    /// <summary>
    /// Complete mapped ActualText paint extent for logical line construction. Public advance,
    /// glyph, clipping and edit geometry continue to describe the original painted span.
    /// </summary>
    internal double LogicalLayoutAdvance => StoredLogicalLayoutAdvance ?? Advance;
    internal void SetLogicalLayoutAdvance(double advance) => StoredLogicalLayoutAdvance = advance;
    /// <summary>Closed ActualText's base-paint normal offset, independent of the first mark's origin.</summary>
    internal void SetLogicalLayoutBaselineOffset(double offset, double along = 0D) => StoredLogicalLayoutBaselineOffset = (offset, along);
    internal double LogicalLayoutBaselineOffset => StoredLogicalLayoutBaselineOffset?.Across ?? 0D;
    internal double LogicalLayoutX => StoredLogicalLayoutBaselineOffset is not { } offset ? X
        : X - Math.Sin(RotationDegrees * Math.PI / 180D) * offset.Across + Math.Cos(RotationDegrees * Math.PI / 180D) * offset.Along;
    internal double LogicalLayoutY => StoredLogicalLayoutBaselineOffset is not { } offset ? Y
        : Y + Math.Cos(RotationDegrees * Math.PI / 180D) * offset.Across + Math.Sin(RotationDegrees * Math.PI / 180D) * offset.Along;
    /// <summary>Fill color used for visual text rendering, when it could be read from the content stream.</summary>
    public OfficeColor? Color => _style.Color;

    // A positioned glyph can be its own span, and neighbouring spans nearly always share their font, paint and
    // scale. Those values are held in one shared immutable object instead of inline in every span.
    private TextStyle _style;
    /// <summary>True when the text span should be painted during visual rendering.</summary>
    public bool IsVisible => HasFlag(VisibleFlag);
    /// <summary>Baseline rotation in PDF user-space degrees, where positive angles are counter-clockwise.</summary>
    public double RotationDegrees => _rare?.RotationDegrees ?? 0D;
    /// <summary>Active content-stream-scoped marked-content identifier from a tagged PDF, when present.</summary>
    public int? MarkedContentId => HasFlag(MarkedContentIdFlag) ? _markedContentId : null;
    /// <summary>Form XObject or other content-stream object owning the MCID, or null for page content.</summary>
    public int? ContentStreamObjectNumber => _style.ContentStreamObjectNumber;
    private int _markedContentId;
    /// <summary>Optional visual clipping path in page top-left coordinates.</summary>
    internal PdfPageClipPath? ClipPath { get; private set; }
    internal string? DrawingFontFamily => _style.DrawingFontFamily;
    internal bool HasCompositeDrawingFont => string.Equals(_style.DrawingFontSource?.FontSubtype, "Type0", StringComparison.Ordinal);
    internal double PaintOrder { get; private set; }
    internal PdfContentOrderKey? ContentOrderKey { get; private set; }
    /// <summary>Identifies this span among all spans, for run sets and maps that index spans by number.</summary>
    internal long RunId { get; private set; }
    // Source-run occurrence within a text-show operator, assigned by encoded-glyph reading.
    internal int GlyphSourceRunOrdinal { get; set; }
    internal PdfContentOrderKey? TextObjectOrderKey { get; private set; }
    internal int LogicalLineBreaksBefore { get; private set; }
    internal bool LogicalLeadingSpace => HasFlag(LogicalLeadingSpaceFlag);
    internal bool LogicalTrailingSpace => HasFlag(LogicalTrailingSpaceFlag);
    internal IReadOnlyList<int>? EmbeddedLineBreakCounts => _rare?.EmbeddedLineBreakCounts;
    internal IReadOnlyList<double>? CharacterAdvances { get; private set; }
    // Measured offsets from X for logical characters that follow trimmed painted whitespace.
    internal double[]? LeadingTrimmedCharacterBoundaries {
        get => _rare?.LeadingTrimmedCharacterBoundaries;
        set { if (value != null || _rare != null) Rare.LeadingTrimmedCharacterBoundaries = value; }
    }
    // Kerned text is common, so its runs do not need the side object for this alone.
    internal PdfSpacedGlyphCenters? SpacedPaintedGlyphCenters { get; set; }
    internal IReadOnlyList<int>? GlyphCharacterLengths { get; private set; }
    internal IReadOnlyList<byte[]>? GlyphBytes { get; private set; }
    internal IReadOnlyList<double>? GlyphPaintedAdvances { get; private set; }
    // The parser's direction is 1 or -1, and spans built without one use 0; any other value lives in the rare state.
    internal double CharacterAdvanceDirection => HasFlag(ForwardAdvanceFlag) ? 1D : HasFlag(BackwardAdvanceFlag) ? -1D
        : HasFlag(OtherAdvanceDirectionFlag) ? _rare!.CharacterAdvanceDirection : 0D;
    /// <summary>PDF text rendering mode active for this span (0 through 7).</summary>
    public int TextRenderingMode => _style.TextRenderingMode;
    // A fallback solid color does not establish the contrast of unresolved PDF paint.
    internal bool HasUnresolvedPaint { get => HasFlag(UnresolvedPaintFlag); private set => SetFlag(UnresolvedPaintFlag, value); }
    // Color describes one channel; fill-and-stroke text can retain a visible second channel.
    internal bool HasAdditionalVisiblePaint { get => HasFlag(AdditionalVisiblePaintFlag); private set => SetFlag(AdditionalVisiblePaintFlag, value); }
    // Conservative page-space envelope for visible stroke paint beyond glyph bounds.
    internal double VisibleStrokePadding {
        get => _rare?.VisibleStrokePadding ?? 0D;
        private set { if (BitConverter.DoubleToInt64Bits(value) != 0L || _rare != null) Rare.VisibleStrokePadding = value; }
    }
    internal void SetVisibleStrokePadding(double padding) => VisibleStrokePadding = padding;
    // Visible glyph-outline stroke of modes 1, 2, 5 and 6: paint (with opacity) and page-space line width.
    internal (OfficeColor Color, double Width, IReadOnlyList<double>? DashPattern, double DashOffset, OfficeStrokeLineCap Cap, OfficeStrokeLineJoin Join, double MiterLimit)? OutlineStroke {
        get => _rare?.OutlineStroke;
        private set { if (value.HasValue || _rare != null) Rare.OutlineStroke = value; }
    }
    internal void SetOutlineStroke(OfficeColor color, double width, IReadOnlyList<double>? dashPattern, double dashOffset, OfficeStrokeLineCap cap = OfficeStrokeLineCap.Butt,
        OfficeStrokeLineJoin join = OfficeStrokeLineJoin.Miter, double miterLimit = 10D) =>
        OutlineStroke = (color, width, dashPattern, dashOffset, cap, join, miterLimit);
    internal void MarkAdditionalVisiblePaint() => HasAdditionalVisiblePaint = true;
    internal void MarkUnresolvedPaint() => HasUnresolvedPaint = true;
    internal bool CanRestamp { get => HasFlag(CanRestampFlag); private set => SetFlag(CanRestampFlag, value); }
    internal bool CanScaleAggregateAdvance => HasFlag(CanScaleAggregateAdvanceFlag);
    internal double RestampFontSize => _style.RestampFontSize;
    /// <summary>The horizontal scaling (Tz) that the advances of the run include, as a factor.</summary>
    internal double HorizontalScale {
        get => _style.HorizontalScale;
        set { if (value != _style.HorizontalScale) _style = _style.WithHorizontalScale(value); }
    }
    internal string RestampText { get; private set; }
    // Authored Tf size remains in text space when layout clones expose a page-space FontSize.
    internal double TextSpaceFontSize => _style.TextSpaceFontSize;
    /// <summary>The size of the text on the page. The run can still hold the size it was written with, before the page scales it.</summary>
    internal double PageFontSize => TextToPageTransform is { } matrix
        ? Math.Abs(TextSpaceFontSize) * Math.Sqrt(matrix.C * matrix.C + matrix.D * matrix.D)
        : RestampFontSize > 0D ? RestampFontSize : FontSize;
    internal Matrix2D? TextToPageTransform {
        get {
            if (!HasFlag(TextToPageTransformFlag)) return null;
            TextStyle style = _style;
            RareState? rare = _rare;
            return rare is { HasTransformOrigin: true }
                ? new Matrix2D(style.TransformA, style.TransformB, style.TransformC, style.TransformD, rare.TransformOriginX, rare.TransformOriginY)
                : new Matrix2D(style.TransformA, style.TransformB, style.TransformC, style.TransformD, X, Y);
        }
    }

    /// <summary>
    /// Page-space lengths of the text unit along and across the baseline, or 1 without a transform. Layout asks for
    /// them several times per span, so they are read from the stored matrix without copying it into a nullable.
    /// </summary>
    internal void GetTextToPageScales(out double alongScale, out double normalScale) {
        alongScale = 1D;
        normalScale = 1D;
        if (!HasFlag(TextToPageTransformFlag)) return;
        TextStyle style = _style;
        alongScale = Math.Sqrt(style.TransformA * style.TransformA + style.TransformB * style.TransformB);
        normalScale = Math.Abs(style.TransformA * style.TransformD - style.TransformB * style.TransformC) / alongScale;
    }
    internal string? VisualPaintIdentity => _style.VisualPaintIdentity;
    /// <summary>True when marked-content ActualText replaced the logical text.</summary>
    public bool HasActualText => HasFlag(ActualTextFlag);
    private bool ExactActualTextGlyphMappingMarked { get => HasFlag(ExactActualTextGlyphMappingFlag); set => SetFlag(ExactActualTextGlyphMappingFlag, value); }
    /// <summary>A closed inline scope proved that ActualText repeats this run's original decoded paint.</summary>
    internal bool HasExactActualTextGlyphMapping => ExactActualTextGlyphMappingMarked &&
        string.Equals(SourceActualText, Text, StringComparison.Ordinal) && string.Equals(RestampText, Text, StringComparison.Ordinal);
    /// <summary>Records the parser's completed scope proof; glyph arrays are validated separately.</summary>
    internal void MarkExactActualTextGlyphMapping() => ExactActualTextGlyphMappingMarked = true;
    internal string? SourceActualText {
        get => _rare?.SourceActualText;
        private set { if (value != null || _rare != null) Rare.SourceActualText = value; }
    }
    internal void SetSourceActualText(string text) => SourceActualText = text;
    internal bool IsType3Font => HasFlag(Type3FontFlag);
    internal bool GlyphSequenceProgressesLeftToRight => HasFlag(GlyphSequenceLeftToRightFlag);
    internal bool IsPaintedGlyphProjection { get => HasFlag(PaintedGlyphProjectionFlag); private set => SetFlag(PaintedGlyphProjectionFlag, value); }
    internal string? LogicalDrawingText {
        get => _rare?.LogicalDrawingText;
        private set { if (value != null || _rare != null) Rare.LogicalDrawingText = value; }
    }
    internal void SetLogicalDrawingText(string text) => LogicalDrawingText = text;
    internal IReadOnlyList<string>? LogicalGlyphTexts {
        get => _rare?.LogicalGlyphTexts;
        private set { if (value != null || _rare != null) Rare.LogicalGlyphTexts = value; }
    }
    /// <summary>
    /// The number of characters each painted glyph gives to <see cref="Text"/>, for a run with right-to-left letters
    /// whose glyphs follow one another from left to right. Its text is then in visual order.
    /// </summary>
    internal IReadOnlyList<int>? VisualGlyphLengths {
        get => _rare?.VisualGlyphLengths;
        set { if (value != null || _rare != null) Rare.VisualGlyphLengths = value; }
    }
    /// <summary>
    /// Where a run of a font for vertical writing lies as a line that runs down its column. The run itself still has the
    /// place and the widths of horizontal text.
    /// </summary>
    internal PdfVerticalColumn? VerticalColumn {
        get => _rare?.VerticalColumn;
        set { if (value != null || _rare != null) Rare.VerticalColumn = value; }
    }
    /// <summary>The text of a run whose font names only some of its glyphs, with the others marked.</summary>
    internal PdfPartlyMappedText? PartlyMappedText {
        get => _rare?.PartlyMappedText;
        set { if (value != null || _rare != null) Rare.PartlyMappedText = value; }
    }
    /// <summary>
    /// Whether the run has a space on its right or left side. Replacement text of right-to-left words is in reading
    /// order, so it starts on the right; other runs keep the spaces of the sides they were painted on.
    /// </summary>
    internal bool HasSpaceOnSide(bool right) =>
        right != (HasActualText && OfficeTextElements.ResolveBaseDirection(Text) == OfficeTextDirection.RightToLeft)
            ? LogicalTrailingSpace || Text.Length > 0 && char.IsWhiteSpace(Text[Text.Length - 1])
            : LogicalLeadingSpace || Text.Length > 0 && char.IsWhiteSpace(Text[0]);
    /// <summary>The painted glyph lengths of a part of <see cref="Text"/>, or null when the run or the part has no order to restore.</summary>
    internal IReadOnlyList<int>? SliceVisualGlyphLengths(int start, int length) {
        if (VisualGlyphLengths is not { } glyphs) return null;
        var slice = new List<int>();
        int offset = 0;
        for (int glyph = 0; glyph < glyphs.Count && offset < start + length; glyph++) {
            int from = Math.Max(start, offset);
            offset += glyphs[glyph];
            int to = Math.Min(start + length, offset);
            if (to > from) slice.Add(to - from);
        }
        return slice.Count > 1 ? slice : null;
    }
    internal void SetLogicalGlyphTexts(IReadOnlyList<string> texts) => LogicalGlyphTexts = texts;
    internal void MarkPaintedGlyphProjection() => IsPaintedGlyphProjection = true;
    // Word spacing was set but the run has no space code for it to move, so its glyphs sit at their scaled
    // aggregate positions even though CanScaleAggregateAdvance is false.
    internal bool HasUnusedWordSpacing { get => HasFlag(UnusedWordSpacingFlag); private set => SetFlag(UnusedWordSpacingFlag, value); }
    internal void MarkUnusedWordSpacing() => HasUnusedWordSpacing = true;
    /// <summary>The run is the hidden text of a scanned page: a reader sees the same words in the image over it.</summary>
    internal bool IsScannedPageText { get => HasFlag(ScannedPageTextFlag); private set => SetFlag(ScannedPageTextFlag, value); }
    internal void MarkScannedPageText() => IsScannedPageText = true;
    /// <summary>True when the positions of the span's glyphs follow from its advance.</summary>
    internal bool CanLocateGlyphsByAggregateAdvance => CanScaleAggregateAdvance || HasUnusedWordSpacing;
    /// <summary>True when this span came from PDF content explicitly marked as an /Artifact.</summary>
    public bool IsArtifactContent => HasFlag(ArtifactContentFlag);
    /// <summary>Creates a new text span.</summary>
    public PdfTextSpan(
        string text,
        string fontResource,
        double fontSize,
        double x,
        double y,
        double advance = 0,
        OfficeColor? color = null,
        bool isVisible = true,
        double rotationDegrees = 0D,
        string? baseFont = null)
        : this(
            text,
            fontResource,
            fontSize,
            x,
            y,
            advance,
            color,
            isVisible,
            rotationDegrees,
            baseFont,
            null,
            fontWeight: null,
            fontDescriptorFlags: null) {
    }

    /// <summary>Creates a new text span with explicit PDF font descriptor style evidence.</summary>
    public PdfTextSpan(
        string text,
        string fontResource,
        double fontSize,
        double x,
        double y,
        double advance,
        OfficeColor? color,
        bool isVisible,
        double rotationDegrees,
        string? baseFont,
        int? fontWeight,
        int? fontDescriptorFlags)
        : this(
            text,
            fontResource,
            fontSize,
            x,
            y,
            advance,
            color,
            isVisible,
            rotationDegrees,
            baseFont,
            null,
            fontWeight: fontWeight,
            fontDescriptorFlags: fontDescriptorFlags) {
    }

    internal PdfTextSpan(
        string text,
        string fontResource,
        double fontSize,
        double x,
        double y,
        double advance,
        OfficeColor? color,
        bool isVisible,
        double rotationDegrees,
        string? baseFont,
        PdfPageClipPath? clipPath,
        double paintOrder = 0D,
        string? drawingFontFamily = null,
        int logicalLineBreaksBefore = 0,
        bool logicalLeadingSpace = false,
        bool logicalTrailingSpace = false,
        PdfContentOrderKey? contentOrderKey = null,
        IReadOnlyList<double>? characterAdvances = null,
        int textRenderingMode = 0,
        bool canRestamp = true,
        double? restampFontSize = null,
        string? restampText = null,
        bool canScaleAggregateAdvance = true,
        int? markedContentId = null,
        int? contentStreamObjectNumber = null,
        PdfContentOrderKey? textObjectOrderKey = null,
        Matrix2D? textToPageTransform = null,
        string? visualPaintIdentity = null,
        IReadOnlyList<int>? glyphCharacterLengths = null,
        IReadOnlyList<byte[]>? glyphBytes = null,
        IReadOnlyList<double>? glyphPaintedAdvances = null,
        double characterAdvanceDirection = 0D,
        bool hasActualText = false,
        bool isType3Font = false,
        bool glyphSequenceProgressesLeftToRight = false,
        bool isArtifactContent = false,
        int? fontWeight = null,
        int? fontDescriptorFlags = null,
        IReadOnlyList<int>? embeddedLineBreakCounts = null,
        bool adoptEvidenceArrays = false,
        PdfFontResource? drawingFontSource = null,
        PdfTextSpan? styleSource = null) {
        if (fontWeight.HasValue && (fontWeight.Value < 1 || fontWeight.Value > 1000)) {
            throw new ArgumentOutOfRangeException(nameof(fontWeight));
        }
        if (fontDescriptorFlags < 0) throw new ArgumentOutOfRangeException(nameof(fontDescriptorFlags));
        RunId = PdfRunIds.Next();
        Text = text;
        // A copy keeps its source's font identity and authored size, including a family that is read on demand.
        TextStyle? source = styleSource?._style;
        _style = source is null
            ? TextStyle.Share(fontResource, baseFont, fontWeight, fontDescriptorFlags, drawingFontFamily, drawingFontSource, color,
                contentStreamObjectNumber, textRenderingMode, visualPaintIdentity, fontSize, restampFontSize ?? fontSize, textToPageTransform)
            : TextStyle.Share(source.FontResource, source.BaseFont, source.FontWeight, source.FontDescriptorFlags, source.DeclaredDrawingFontFamily,
                source.DrawingFontSource, color, contentStreamObjectNumber, textRenderingMode, visualPaintIdentity,
                source.TextSpaceFontSize, restampFontSize ?? fontSize, textToPageTransform);
        FontSize = fontSize;
        X = x;
        Y = y;
        Advance = advance;
        int flags = 0;
        if (isVisible) flags |= VisibleFlag;
        if (BitConverter.DoubleToInt64Bits(rotationDegrees) != 0L) Rare.RotationDegrees = rotationDegrees;
        if (markedContentId is int mcid) {
            _markedContentId = mcid;
            flags |= MarkedContentIdFlag;
        }
        ClipPath = clipPath;
        PaintOrder = paintOrder;
        LogicalLineBreaksBefore = logicalLineBreaksBefore;
        if (logicalLeadingSpace) flags |= LogicalLeadingSpaceFlag;
        if (logicalTrailingSpace) flags |= LogicalTrailingSpaceFlag;
        if (embeddedLineBreakCounts is not null) Rare.EmbeddedLineBreakCounts = embeddedLineBreakCounts;
        ContentOrderKey = contentOrderKey;
        TextObjectOrderKey = textObjectOrderKey;
        // Spans never write their evidence arrays after construction. A caller that passes arrays it built for
        // this span, or another span's snapshots, hands them over; anything else is copied.
        CharacterAdvances = Snapshot(characterAdvances, adoptEvidenceArrays);
        GlyphCharacterLengths = SnapshotGlyphCharacterLengths(glyphCharacterLengths, adoptEvidenceArrays);
        // Glyph codes are fresh per decoded glyph and never written after decoding, so spans share them.
        GlyphBytes = glyphBytes is null ? null : (IReadOnlyList<byte[]>?)PdfGlyphCodes.TryPack(glyphBytes) ?? Snapshot(glyphBytes, adoptEvidenceArrays);
        // Without letter or word spacing a glyph advances by exactly its painted width, so one array serves both.
        GlyphPaintedAdvances = glyphPaintedAdvances is not null && CharacterAdvances is not null && HaveSameValues(glyphPaintedAdvances, CharacterAdvances)
            ? CharacterAdvances
            : Snapshot(glyphPaintedAdvances, adoptEvidenceArrays);
        long directionBits = BitConverter.DoubleToInt64Bits(characterAdvanceDirection);
        if (directionBits == BitConverter.DoubleToInt64Bits(1D)) flags |= ForwardAdvanceFlag;
        else if (directionBits == BitConverter.DoubleToInt64Bits(-1D)) flags |= BackwardAdvanceFlag;
        else if (directionBits != 0L) {
            flags |= OtherAdvanceDirectionFlag;
            Rare.CharacterAdvanceDirection = characterAdvanceDirection;
        }
        if (canRestamp) flags |= CanRestampFlag;
        if (canScaleAggregateAdvance) flags |= CanScaleAggregateAdvanceFlag;
        RestampText = restampText ?? text;
        if (textToPageTransform is Matrix2D transform) {
            // The translation is nearly always the span origin; a different one lives in the rare state.
            if (BitConverter.DoubleToInt64Bits(transform.E) != BitConverter.DoubleToInt64Bits(x) ||
                BitConverter.DoubleToInt64Bits(transform.F) != BitConverter.DoubleToInt64Bits(y)) {
                RareState rare = Rare;
                rare.HasTransformOrigin = true;
                rare.TransformOriginX = transform.E;
                rare.TransformOriginY = transform.F;
            }
            flags |= TextToPageTransformFlag;
        }
        if (hasActualText) flags |= ActualTextFlag;
        if (isType3Font) flags |= Type3FontFlag;
        if (glyphSequenceProgressesLeftToRight) flags |= GlyphSequenceLeftToRightFlag;
        if (isArtifactContent) flags |= ArtifactContentFlag;
        _flags = flags;
    }

    private static T[]? Snapshot<T>(IReadOnlyList<T>? values, bool adopt) =>
        values is null ? null : adopt && values is T[] array ? array : values.ToArray();

    private static bool HaveSameValues(IReadOnlyList<double> left, IReadOnlyList<double> right) {
        if (ReferenceEquals(left, right)) return true;
        if (left.Count != right.Count) return false;
        for (int index = 0; index < left.Count; index++) {
            if (BitConverter.DoubleToInt64Bits(left[index]) != BitConverter.DoubleToInt64Bits(right[index])) return false;
        }
        return true;
    }

    // Most glyphs decode to one character, so runs of the same length share one read-only array of ones.
    private const int MaximumSharedGlyphCharacterLengths = 256;
    private static readonly int[]?[] SharedSingleCharacterGlyphLengths = new int[]?[MaximumSharedGlyphCharacterLengths + 1];

    private static int[]? SnapshotGlyphCharacterLengths(IReadOnlyList<int>? lengths, bool adopt) {
        if (lengths is null) return null;
        int count = lengths.Count;
        if (count == 0 || count > MaximumSharedGlyphCharacterLengths) return Snapshot(lengths, adopt);
        for (int index = 0; index < count; index++) {
            if (lengths[index] != 1) return Snapshot(lengths, adopt);
        }
        int[]? shared = SharedSingleCharacterGlyphLengths[count];
        if (shared is null) {
            shared = new int[count];
            for (int index = 0; index < count; index++) shared[index] = 1;
            SharedSingleCharacterGlyphLengths[count] = shared;
        }
        return shared;
    }

    private bool CompleteTextProjectionSuppressed { get => HasFlag(CompleteTextProjectionSuppressedFlag); set => SetFlag(CompleteTextProjectionSuppressedFlag, value); }

    /// <summary>
    /// The immutable font, paint and scale shared by spans that repeat them. Each thread reuses the object it made
    /// last, which covers runs of spans painted in one state without a lookup table. The thread holds it weakly:
    /// a font identity can reference its document's objects, which must not outlive the spans that use them.
    /// </summary>
    private sealed class TextStyle {
        [ThreadStatic] private static WeakReference<TextStyle>? _last;

        internal string FontResource { get; private set; } = string.Empty;
        internal string? BaseFont { get; private set; }
        internal int? FontWeight { get; private set; }
        internal int? FontDescriptorFlags { get; private set; }
        internal string? DeclaredDrawingFontFamily { get; private set; }
        internal PdfFontResource? DrawingFontSource { get; private set; }
        internal OfficeColor? Color { get; private set; }
        internal int? ContentStreamObjectNumber { get; private set; }
        internal int TextRenderingMode { get; private set; }
        internal string? VisualPaintIdentity { get; private set; }
        internal double TextSpaceFontSize { get; private set; }
        internal double RestampFontSize { get; private set; }
        internal double TransformA { get; private set; }
        internal double TransformB { get; private set; }
        internal double TransformC { get; private set; }
        internal double TransformD { get; private set; }
        internal double HorizontalScale { get; private set; } = 1D;

        // The family of an embedded program hashes the program, so a span made from a font reads it only on demand.
        internal string? DrawingFontFamily => DrawingFontSource is PdfFontResource source ? source.DrawingFontFamily : DeclaredDrawingFontFamily;

        internal static TextStyle Share(string fontResource, string? baseFont, int? fontWeight, int? fontDescriptorFlags,
            string? drawingFontFamily, PdfFontResource? drawingFontSource, OfficeColor? color, int? contentStreamObjectNumber,
            int textRenderingMode, string? visualPaintIdentity, double textSpaceFontSize, double restampFontSize, in Matrix2D? transform) {
            Matrix2D matrix = transform.GetValueOrDefault();
            double a = transform.HasValue ? matrix.A : 0D, b = transform.HasValue ? matrix.B : 0D;
            double c = transform.HasValue ? matrix.C : 0D, d = transform.HasValue ? matrix.D : 0D;
            WeakReference<TextStyle>? lastReference = _last;
            if (lastReference is not null && lastReference.TryGetTarget(out TextStyle? last) && last is not null &&
                SameBits(last.TextSpaceFontSize, textSpaceFontSize) && SameBits(last.RestampFontSize, restampFontSize) &&
                SameBits(last.TransformA, a) && SameBits(last.TransformB, b) && SameBits(last.TransformC, c) && SameBits(last.TransformD, d) &&
                last.TextRenderingMode == textRenderingMode && last.ContentStreamObjectNumber == contentStreamObjectNumber &&
                (last.Color is OfficeColor lastColor ? color is OfficeColor paint && lastColor.Equals(paint) : color is null) &&
                last.FontWeight == fontWeight && last.FontDescriptorFlags == fontDescriptorFlags &&
                string.Equals(last.FontResource, fontResource, StringComparison.Ordinal) &&
                string.Equals(last.BaseFont, baseFont, StringComparison.Ordinal) &&
                string.Equals(last.VisualPaintIdentity, visualPaintIdentity, StringComparison.Ordinal) &&
                ReferenceEquals(last.DrawingFontSource, drawingFontSource) &&
                string.Equals(last.DeclaredDrawingFontFamily, drawingFontFamily, StringComparison.Ordinal)) {
                return last;
            }

            var style = new TextStyle {
                FontResource = fontResource,
                BaseFont = baseFont,
                FontWeight = fontWeight,
                FontDescriptorFlags = fontDescriptorFlags,
                DeclaredDrawingFontFamily = drawingFontFamily,
                DrawingFontSource = drawingFontSource,
                Color = color,
                ContentStreamObjectNumber = contentStreamObjectNumber,
                TextRenderingMode = textRenderingMode,
                VisualPaintIdentity = visualPaintIdentity,
                TextSpaceFontSize = textSpaceFontSize,
                RestampFontSize = restampFontSize,
                TransformA = a,
                TransformB = b,
                TransformC = c,
                TransformD = d
            };
            if (lastReference is null) _last = new WeakReference<TextStyle>(style);
            else lastReference.SetTarget(style);
            return style;
        }

        internal static TextStyle CreatePlain(string fontResource, PdfFontResource font, double fontSize, OfficeColor color,
            in Matrix2D transform) => new TextStyle {
            FontResource = fontResource,
            BaseFont = font.BaseFont,
            FontWeight = font.FontWeight,
            FontDescriptorFlags = font.FontDescriptorFlags,
            DrawingFontSource = font,
            Color = color,
            TextSpaceFontSize = fontSize,
            RestampFontSize = fontSize,
            TransformA = transform.A,
            TransformB = transform.B,
            TransformC = transform.C,
            TransformD = transform.D
        };

        internal static readonly TextStyle Released = new TextStyle();

        internal bool MatchesPlain(string fontResource, PdfFontResource font, double fontSize, OfficeColor color, in Matrix2D transform) =>
            SameBits(TextSpaceFontSize, fontSize) && SameBits(TransformA, transform.A) && SameBits(TransformB, transform.B) &&
            SameBits(TransformC, transform.C) && SameBits(TransformD, transform.D) && ReferenceEquals(DrawingFontSource, font) &&
            Color is OfficeColor known && known.Equals(color) && string.Equals(FontResource, fontResource, StringComparison.Ordinal);

        /// <summary>The same text filled in one color, without its rendering mode.</summary>
        internal TextStyle WithTurnedAxes() {
            var style = (TextStyle)MemberwiseClone();
            (style.TransformA, style.TransformB, style.TransformC, style.TransformD) =
                (-TransformA, -TransformB, -TransformC, -TransformD);
            return style;
        }

        internal TextStyle WithPageFontSize(double fontSize) {
            var style = (TextStyle)MemberwiseClone();
            style.RestampFontSize = fontSize;
            return style;
        }

        internal TextStyle WithRenderingMode(int mode) {
            var style = (TextStyle)MemberwiseClone();
            style.TextRenderingMode = mode;
            return style;
        }

        internal TextStyle WithHorizontalScale(double scale) {
            var style = (TextStyle)MemberwiseClone();
            style.HorizontalScale = scale;
            return style;
        }

        internal TextStyle WithFillPaint(OfficeColor color) {
            var style = (TextStyle)MemberwiseClone();
            style.Color = color;
            style.TextRenderingMode = 0;
            return style;
        }

        internal bool HasSameContent(TextStyle other) => ReferenceEquals(this, other) ||
            SameBits(TextSpaceFontSize, other.TextSpaceFontSize) && SameBits(RestampFontSize, other.RestampFontSize) &&
            SameBits(TransformA, other.TransformA) && SameBits(TransformB, other.TransformB) &&
            SameBits(TransformC, other.TransformC) && SameBits(TransformD, other.TransformD) &&
            SameBits(HorizontalScale, other.HorizontalScale) && TextRenderingMode == other.TextRenderingMode &&
            ContentStreamObjectNumber == other.ContentStreamObjectNumber && Nullable.Equals(Color, other.Color) &&
            FontWeight == other.FontWeight && FontDescriptorFlags == other.FontDescriptorFlags &&
            ReferenceEquals(DrawingFontSource, other.DrawingFontSource) &&
            string.Equals(FontResource, other.FontResource, StringComparison.Ordinal) &&
            string.Equals(BaseFont, other.BaseFont, StringComparison.Ordinal) &&
            string.Equals(VisualPaintIdentity, other.VisualPaintIdentity, StringComparison.Ordinal) &&
            string.Equals(DeclaredDrawingFontFamily, other.DeclaredDrawingFontFamily, StringComparison.Ordinal);

        internal int GetContentHash() {
            int hash = SharedData.Mix(FontResource.GetHashCode(), BitConverter.DoubleToInt64Bits(TextSpaceFontSize));
            hash = SharedData.Mix(hash, BitConverter.DoubleToInt64Bits(TransformA));
            hash = SharedData.Mix(hash, BitConverter.DoubleToInt64Bits(TransformB));
            hash = SharedData.Mix(hash, Color.GetHashCode());
            return SharedData.Mix(hash, System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(DrawingFontSource!));
        }

        private static bool SameBits(double left, double right) =>
            BitConverter.DoubleToInt64Bits(left) == BitConverter.DoubleToInt64Bits(right);
    }

    internal PdfTextSpan WithCanRestamp(bool canRestamp) {
        PdfTextSpan copy = CloneSharingGlyphEvidence();
        copy.CanRestamp = canRestamp;
        return copy;
    }

    // Equivalent to a constructor-based clone: glyph and advance arrays are owned snapshots that no
    // span writes after construction, so the copy shares them instead of copying each one again.
    private PdfTextSpan CloneSharingGlyphEvidence() {
        var copy = (PdfTextSpan)MemberwiseClone();
        copy._rare = _rare?.Clone();
        copy.GlyphSourceRunOrdinal = 0; // Preserve the constructor-based clone's source-run identity.
        copy.RunId = PdfRunIds.Next();
        return copy;
    }

    internal PdfTextSpan WithOffset(double deltaX, double deltaY) => new PdfTextSpan(
        Text, FontResource, FontSize, X + deltaX, Y + deltaY, Advance, Color, IsVisible, RotationDegrees, BaseFont, ClipPath,
        PaintOrder, null, LogicalLineBreaksBefore, LogicalLeadingSpace, LogicalTrailingSpace,
        ContentOrderKey, CharacterAdvances, TextRenderingMode, CanRestamp, RestampFontSize, RestampText, CanScaleAggregateAdvance, MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, TextToPageTransform, VisualPaintIdentity, GlyphCharacterLengths, GlyphBytes, GlyphPaintedAdvances, CharacterAdvanceDirection, HasActualText, IsType3Font, GlyphSequenceProgressesLeftToRight, IsArtifactContent, FontWeight, FontDescriptorFlags, EmbeddedLineBreakCounts, adoptEvidenceArrays: true, styleSource: this) { HasUnusedWordSpacing = HasUnusedWordSpacing, IsScannedPageText = IsScannedPageText, DecodingEvidence = DecodingEvidence, CompleteTextProjectionSuppressed = this.CompleteTextProjectionSuppressed, StoredLogicalLayoutAdvance = this.StoredLogicalLayoutAdvance, StoredLogicalLayoutBaselineOffset = this.StoredLogicalLayoutBaselineOffset, LogicalDrawingText = LogicalDrawingText, VisualGlyphLengths = VisualGlyphLengths, LogicalGlyphTexts = LogicalGlyphTexts, LeadingTrimmedCharacterBoundaries = LeadingTrimmedCharacterBoundaries, SpacedPaintedGlyphCenters = SpacedPaintedGlyphCenters, HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection, SourceActualText = SourceActualText, ExactActualTextGlyphMappingMarked = ExactActualTextGlyphMappingMarked };

    internal PdfTextSpan WithVisualFontSize(double fontSize) {
        PdfTextSpan copy = CloneSharingGlyphEvidence();
        copy.FontSize = fontSize;
        return copy;
    }

    /// <summary>The run with marks that were painted on their own beside its first or last letter. They take no room.</summary>
    internal PdfTextSpan WithMarks(string marks, bool atStart, bool leadingSpace, bool trailingSpace) {
        PdfTextSpan copy = CloneSharingGlyphEvidence();
        int place = atStart ? 0 : Text.Length;
        if (VisualGlyphLengths is { } glyphs) {
            // The reader of visual glyphs finds the letter of each mark.
            copy.VisualGlyphLengths = atStart ? marks.Select(static _ => 1).Concat(glyphs).ToArray() : glyphs.Concat(marks.Select(static _ => 1)).ToArray();
        } else if (atStart) {
            // Here the text already is in reading order, and the mark painted last comes first after its letter.
            place = Text.Length > 1 && char.IsSurrogatePair(Text, 0) ? 2 : 1;
            marks = new string(marks.Reverse().ToArray());
        }
        copy.Text = Text.Insert(place, marks);
        if (CharacterAdvances is { } advances && advances.Count == Text.Length) {
            copy.CharacterAdvances = advances.Take(place).Concat(marks.Select(static _ => 0D)).Concat(advances.Skip(place)).ToArray();
        }
        copy.GlyphCharacterLengths = null;
        copy.GlyphBytes = null;
        copy.GlyphPaintedAdvances = null;
        copy.LogicalGlyphTexts = null;
        copy.SpacedPaintedGlyphCenters = null;
        copy.LeadingTrimmedCharacterBoundaries = null;
        if (leadingSpace) copy.SetFlag(LogicalLeadingSpaceFlag, true);
        if (trailingSpace) copy.SetFlag(LogicalTrailingSpaceFlag, true);
        copy.CanRestamp = false;
        return copy;
    }

    /// <summary>The run as a line that runs down a column of vertical writing.</summary>
    internal PdfTextSpan WithVerticalLayout(double x, double y, double rotationDegrees, double advance, string text) {
        PdfTextSpan copy = CloneSharingGlyphEvidence();
        copy.Text = text;
        // Without the matrix, a size that the matrix scales would be lost.
        copy._style = _style.WithPageFontSize(PageFontSize);
        copy.FontSize = PageFontSize;
        copy.X = x;
        copy.Y = y;
        copy.Advance = advance;
        copy.CharacterAdvances = null;
        copy.SpacedPaintedGlyphCenters = null;
        copy.LeadingTrimmedCharacterBoundaries = null;
        copy.StoredLogicalLayoutAdvance = null;
        copy.StoredLogicalLayoutBaselineOffset = null;
        copy.Rare.RotationDegrees = rotationDegrees;
        copy.VerticalColumn = null;
        copy.SetFlag(TextToPageTransformFlag, false);
        copy.SetFlag(GlyphSequenceLeftToRightFlag, false);
        copy.CanRestamp = false;
        return copy;
    }

    /// <summary>The run's glyphs filled in opaque black without its clip, stroke or rendering mode, for reading their outlines.</summary>
    internal PdfTextSpan WithClipOutlinePaint() {
        PdfTextSpan copy = CloneSharingGlyphEvidence();
        copy.OutlineStroke = null;
        copy._style = _style.WithFillPaint(OfficeColor.Black);
        copy.ClipPath = null;
        copy.SetFlag(VisibleFlag, true);
        return copy;
    }

    /// <summary>The outline of a run that is filled and stroked, without its fill.</summary>
    internal PdfTextSpan WithStrokeOnly() {
        PdfTextSpan copy = CloneSharingGlyphEvidence();
        copy._style = _style.WithRenderingMode(TextRenderingMode >= 4 ? 5 : 1);
        return copy;
    }

    /// <summary>Replaces displayed text with its painted form while retaining editable logical text.</summary>
    internal PdfTextSpan WithVisualText(string text) => new PdfTextSpan(
        text, FontResource, FontSize, X, Y, Advance, Color, IsVisible, RotationDegrees, BaseFont, ClipPath,
        PaintOrder, null, LogicalLineBreaksBefore, LogicalLeadingSpace, LogicalTrailingSpace,
        ContentOrderKey, CharacterAdvances, TextRenderingMode, CanRestamp, RestampFontSize, RestampText, CanScaleAggregateAdvance, MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, TextToPageTransform, VisualPaintIdentity, GlyphCharacterLengths, GlyphBytes, GlyphPaintedAdvances, CharacterAdvanceDirection, HasActualText, IsType3Font, GlyphSequenceProgressesLeftToRight, IsArtifactContent, FontWeight, FontDescriptorFlags, text.Length == Text.Length ? EmbeddedLineBreakCounts : null, adoptEvidenceArrays: true, styleSource: this) { HasUnusedWordSpacing = HasUnusedWordSpacing, IsScannedPageText = IsScannedPageText, DecodingEvidence = DecodingEvidence, CompleteTextProjectionSuppressed = this.CompleteTextProjectionSuppressed, StoredLogicalLayoutAdvance = this.StoredLogicalLayoutAdvance, StoredLogicalLayoutBaselineOffset = this.StoredLogicalLayoutBaselineOffset, LogicalDrawingText = LogicalDrawingText ?? Text, LogicalGlyphTexts = text.Length == Text.Length ? LogicalGlyphTexts : null, LeadingTrimmedCharacterBoundaries = text == Text ? LeadingTrimmedCharacterBoundaries : null, SpacedPaintedGlyphCenters = text == Text ? SpacedPaintedGlyphCenters : null, HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection, SourceActualText = SourceActualText, ExactActualTextGlyphMappingMarked = ExactActualTextGlyphMappingMarked };

    /// <summary>
    /// Returns one painted glyph of this run at its own origin. The glyph advance is its painted
    /// width, so the slice can be scaled to its advance even when the run used character spacing.
    /// </summary>
    internal PdfTextSpan WithPaintedGlyph(int glyphIndex, int characterOffset, double x, double y,
        PdfPageClipPath? clipPath = null, double? drawnAdvance = null) {
        int characterLength = GlyphCharacterLengths![glyphIndex];
        string text = Text.Substring(characterOffset, characterLength);
        double paintedAdvance = drawnAdvance ?? GlyphPaintedAdvances![glyphIndex];
        Matrix2D? glyphTransform = TextToPageTransform is Matrix2D matrix
            ? new Matrix2D(matrix.A, matrix.B, matrix.C, matrix.D, x, y) : null;
        var characterAdvances = new double[characterLength];
        for (int index = 0; index < characterLength; index++) characterAdvances[index] = CharacterAdvances![characterOffset + index];
        return new PdfTextSpan(
            text, FontResource, FontSize, x, y, paintedAdvance, Color, IsVisible, RotationDegrees, BaseFont, clipPath ?? ClipPath,
            PaintOrder, null, 0, false, false,
            ContentOrderKey, characterAdvances, TextRenderingMode, false, RestampFontSize, text, true, MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, glyphTransform, VisualPaintIdentity,
            new[] { characterLength }, GlyphBytes is null ? null : new[] { GlyphBytes[glyphIndex] }, new[] { paintedAdvance }, CharacterAdvanceDirection, HasActualText, IsType3Font, false, IsArtifactContent, FontWeight, FontDescriptorFlags, adoptEvidenceArrays: true, styleSource: this) {
            HasUnusedWordSpacing = HasUnusedWordSpacing, IsScannedPageText = IsScannedPageText, DecodingEvidence = DecodingEvidence, CompleteTextProjectionSuppressed = this.CompleteTextProjectionSuppressed,
            LogicalDrawingText = LogicalGlyphTexts is { } logicalGlyphs ? logicalGlyphs[glyphIndex] : LogicalDrawingText?.Length == Text.Length
                ? LogicalDrawingText.Substring(characterOffset, characterLength)
                : GlyphCharacterLengths!.Count == 1 ? LogicalDrawingText : null,
            LogicalGlyphTexts = LogicalGlyphTexts is { } glyphTexts ? new[] { glyphTexts[glyphIndex] } : null,
            HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection,
            SourceActualText = GlyphCharacterLengths!.Count == 1 ? SourceActualText : null,
            ExactActualTextGlyphMappingMarked = ExactActualTextGlyphMappingMarked
        };
    }

    /// <summary>Displays a single-glyph run as one Unicode scalar, such as an alias for a ligature glyph.</summary>
    internal PdfTextSpan WithVisualGlyph(int glyphScalar) {
        string glyphText = char.ConvertFromUtf32(glyphScalar);
        double[]? advances = CharacterAdvances == null ? null : glyphText.Length == 1
            ? new[] { CharacterAdvances.Sum() } : new[] { CharacterAdvances.Sum(), 0D };
        return new PdfTextSpan(
            glyphText, FontResource, FontSize, X, Y, Advance, Color, IsVisible, RotationDegrees, BaseFont, ClipPath,
            PaintOrder, null, LogicalLineBreaksBefore, LogicalLeadingSpace, LogicalTrailingSpace,
            ContentOrderKey, advances, TextRenderingMode, CanRestamp, RestampFontSize, RestampText, CanScaleAggregateAdvance, MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, TextToPageTransform, VisualPaintIdentity, new[] { glyphText.Length }, GlyphBytes, GlyphPaintedAdvances, CharacterAdvanceDirection, HasActualText, IsType3Font, GlyphSequenceProgressesLeftToRight, IsArtifactContent, FontWeight, FontDescriptorFlags, glyphText.Length == Text.Length ? EmbeddedLineBreakCounts : null, adoptEvidenceArrays: true, styleSource: this) { HasUnusedWordSpacing = HasUnusedWordSpacing, IsScannedPageText = IsScannedPageText, DecodingEvidence = DecodingEvidence, CompleteTextProjectionSuppressed = this.CompleteTextProjectionSuppressed, StoredLogicalLayoutAdvance = this.StoredLogicalLayoutAdvance, StoredLogicalLayoutBaselineOffset = this.StoredLogicalLayoutBaselineOffset, LogicalDrawingText = LogicalDrawingText ?? Text, LogicalGlyphTexts = LogicalGlyphTexts, HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection, SourceActualText = SourceActualText, ExactActualTextGlyphMappingMarked = ExactActualTextGlyphMappingMarked };
    }

    // Layout and rendering measure the transformed glyph height. Raw extraction still exposes
    // the authored Tf operand, which can be 1 when a producer puts scaling in Tm or cm.
    // For a span its caller owns and has not shared yet: the same change as WithPageFontSize, without a copy.
    internal void ApplyPageFontSize() {
        if (RestampFontSize > 0D && !double.IsNaN(RestampFontSize) && !double.IsInfinity(RestampFontSize) &&
            Math.Abs(RestampFontSize - FontSize) > 0.000001D) {
            FontSize = RestampFontSize;
        }
    }

    /// <summary>
    /// The run as the page draws it. A negative font size turns the glyphs and their advances by half a circle, so it
    /// becomes the same positive size on turned axes.
    /// </summary>
    internal PdfTextSpan ForDrawing() {
        if (!(RestampFontSize < 0D) || !(FontSize < 0D) || double.IsInfinity(RestampFontSize)) return WithPageFontSize();
        PdfTextSpan copy = CloneSharingGlyphEvidence();
        copy.FontSize = -RestampFontSize;
        double turned = RotationDegrees > 0D ? RotationDegrees - 180D : RotationDegrees + 180D;
        copy.Rare.RotationDegrees = Math.Abs(turned) <= 0.000001D ? 0D : turned;
        copy._style = _style.WithTurnedAxes();
        copy.CharacterAdvances = Negate(CharacterAdvances);
        copy.CanRestamp = false;
        return copy;

        static double[]? Negate(IReadOnlyList<double>? values) {
            if (values == null) return null;
            var negated = new double[values.Count];
            for (int index = 0; index < negated.Length; index++) negated[index] = -values[index];
            return negated;
        }
    }

    internal PdfTextSpan WithPageFontSize() =>
        RestampFontSize > 0D && !double.IsNaN(RestampFontSize) && !double.IsInfinity(RestampFontSize) &&
        Math.Abs(RestampFontSize - FontSize) > 0.000001D
            ? WithVisualFontSize(RestampFontSize)
            : this;

    internal PdfTextSpan WithLayoutGeometry(double x, double y, double angle, double sourcePageHeight) => new PdfTextSpan(
        Text, FontResource, FontSize, x, y, Advance, Color, IsVisible, angle, BaseFont, null,
        PaintOrder, null, LogicalLineBreaksBefore, LogicalLeadingSpace, LogicalTrailingSpace,
        ContentOrderKey, CharacterAdvances, TextRenderingMode, false, RestampFontSize, RestampText, CanScaleAggregateAdvance,
        MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, null, VisualPaintIdentity, GlyphCharacterLengths,
        GlyphBytes, GlyphPaintedAdvances, CharacterAdvanceDirection, HasActualText, IsType3Font,
        GlyphSequenceProgressesLeftToRight, IsArtifactContent, FontWeight, FontDescriptorFlags, EmbeddedLineBreakCounts, adoptEvidenceArrays: true, styleSource: this) {
        // The internal layout proxy has no source-space clip. Retain the original eligibility
        // decision so removing that coordinate-dependent clip cannot expose complete cell text.
        HasUnusedWordSpacing = HasUnusedWordSpacing, IsScannedPageText = IsScannedPageText, DecodingEvidence = DecodingEvidence, 
        CompleteTextProjectionSuppressed = !CanProjectCompleteText(sourcePageHeight),
        StoredLogicalLayoutAdvance = StoredLogicalLayoutAdvance,
        StoredLogicalLayoutBaselineOffset = StoredLogicalLayoutBaselineOffset,
        LogicalDrawingText = LogicalDrawingText,
        VisualGlyphLengths = VisualGlyphLengths, LogicalGlyphTexts = LogicalGlyphTexts,
        LeadingTrimmedCharacterBoundaries = LeadingTrimmedCharacterBoundaries, SpacedPaintedGlyphCenters = SpacedPaintedGlyphCenters,
        HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection,
        SourceActualText = SourceActualText, ExactActualTextGlyphMappingMarked = ExactActualTextGlyphMappingMarked
    };

    internal bool CanProjectCompleteText(double? pageHeight) {
        if (CompleteTextProjectionSuppressed || !IsVisible && !IsScannedPageText || Color?.A <= 3 || string.IsNullOrEmpty(Text)) return false;
        if (!ClipPath.HasValue) return true;
        if (!pageHeight.HasValue) return false;

        PdfPageClipPath clip = ClipPath.Value;
        if (!clip.IsRectangle || !clip.IsExact || clip.ContainsTextClipping) return false;
        if (Math.Abs(RotationDegrees) > 0.01D) return IsRotatedTextInside(clip, pageHeight.Value, FontSize * 0.8D, 0.05D);
        // Extracted spans expose a baseline rather than font ascent/descent metrics. Use the painted
        // glyph box approximation here so tight producer cell clips do not look like partial text.
        const double approximateAscentFactor = 0.8D;
        double width = Advance > 0D ? Advance : PdfUnicodeScalarAnalysis.CountScalars(Text) * FontSize * 0.55D;
        double height = Math.Max(1D, FontSize);
        double left = X;
        double top = pageHeight.Value - Y - FontSize * approximateAscentFactor;
        const double tolerance = 0.05D;
        return left + tolerance >= clip.X &&
               top + tolerance >= clip.Y &&
               left + width <= clip.X + clip.Width + tolerance &&
               top + height <= clip.Y + clip.Height + tolerance;
    }

    // The same glyph box as for level text, turned around the start of the baseline.
    private bool IsRotatedTextInside(PdfPageClipPath clip, double pageHeight, double height, double tolerance) {
        double width = Advance > 0D ? Advance : PdfUnicodeScalarAnalysis.CountScalars(Text) * FontSize * 0.55D;
        double angle = RotationDegrees * Math.PI / 180D, cos = Math.Cos(angle), sin = Math.Sin(angle);
        double left = double.MaxValue, top = double.MaxValue, right = double.MinValue, bottom = double.MinValue;
        for (int corner = 0; corner < 4; corner++) {
            double along = (corner & 1) == 0 ? 0D : width, up = (corner & 2) == 0 ? 0D : height;
            double x = X + along * cos - up * sin, y = pageHeight - (Y + along * sin + up * cos);
            left = Math.Min(left, x); right = Math.Max(right, x);
            top = Math.Min(top, y); bottom = Math.Max(bottom, y);
            if (x + tolerance < clip.X || x - tolerance > clip.X + clip.Width || y + tolerance < clip.Y || y - tolerance > clip.Y + clip.Height) return false;
        }
        // The tolerance is for the outer strokes, not for a small letter right beside the clip.
        return tolerance < 0.1D || right > clip.X && left < clip.X + clip.Width && bottom > clip.Y && top < clip.Y + clip.Height;
    }

    internal bool CanProjectCompleteText(PdfLogicalPage page) {
        return IsVisible && CanProjectCompleteText(page.Height) && IntersectsPageBoundary(page);
    }

    /// <summary>
    /// Whether the page shows the text well enough to read all of it: a clip or the edge of the page may touch the outer
    /// strokes, but the letters show from the baseline to half their size. For output that leaves out what doesn't pass.
    /// </summary>
    internal bool CanProjectReadableText(PdfLogicalPage page) {
        if (page.IsUndecodedText(this)) return false;
        if (CanProjectCompleteText(page)) return true;
        if (CompleteTextProjectionSuppressed || !IsVisible || Color?.A <= 3 || string.IsNullOrEmpty(Text) || !IntersectsPageBoundary(page) ||
            ClipPath is not { IsRectangle: true, IsExact: true, ContainsTextClipping: false } clip) return false;
        return IsRotatedTextInside(clip, page.Height, FontSize * 0.5D, FontSize * 0.15D);
    }

    internal bool CanProjectPositionedHtmlText(PdfLogicalPage page) {
        if (!IsVisible || Color?.A <= 3 || string.IsNullOrEmpty(Text) ||
            !IntersectsPageBoundary(page)) return false;
        if (!ClipPath.HasValue) return !CompleteTextProjectionSuppressed;
        if (Math.Abs(RotationDegrees) > 0.01D) return false;

        PdfPageClipPath clip = ClipPath.Value;
        if (!clip.IsRectangle || !clip.IsExact || clip.ContainsTextClipping) return false;
        // Positioned review uses a browser font. The cap-height approximation keeps
        // legitimately visible canvas text inside tight producer rectangles.
        double width = Advance > 0D ? Advance : PdfUnicodeScalarAnalysis.CountScalars(Text) * FontSize * 0.55D;
        double top = page.Height - Y - FontSize * 0.7D;
        const double tolerance = 0.05D;
        return X + tolerance >= clip.X &&
            top + tolerance >= clip.Y &&
            X + width <= clip.X + clip.Width + tolerance &&
            top + Math.Max(1D, FontSize) <= clip.Y + clip.Height + tolerance;
    }

    internal bool IsCompletelyWithinPageBoundary(PdfLogicalPage page) =>
        IsCompletelyWithinBox(page.Geometry.EffectiveBox);

    internal bool IsCompletelyWithinBox(PdfPageBox? boundary) {
        if (boundary == null) return false;
        PdfTextSpanBounds bounds = PdfTextSpanGeometry.GetAxisAlignedBounds(this);
        const double tolerance = 0.05D;
        return bounds.Left >= boundary.Left - tolerance &&
            bounds.Right <= boundary.Right + tolerance &&
            bounds.Bottom >= boundary.Bottom - tolerance &&
            bounds.Top <= boundary.Top + tolerance;
    }

    internal bool IntersectsPageBoundary(PdfLogicalPage page) {
        PdfPageBox? boundary = page.Geometry.EffectiveBox;
        if (boundary == null) return false;
        PdfTextSpanBounds bounds = PdfTextSpanGeometry.GetAxisAlignedBounds(this);
        const double tolerance = 0.05D;
        return bounds.Right > boundary.Left + tolerance &&
            bounds.Left < boundary.Right - tolerance &&
            bounds.Top > boundary.Bottom + tolerance &&
            bounds.Bottom < boundary.Top - tolerance;
    }
}

/// <summary>The text of a run whose font names only some of its glyphs, with the glyph lengths when it is in visual order.</summary>
internal sealed record PdfPartlyMappedText(string Text, IReadOnlyList<int>? VisualGlyphLengths);
