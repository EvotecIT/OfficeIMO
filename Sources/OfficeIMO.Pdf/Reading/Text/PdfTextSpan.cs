using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// A piece of text extracted from a PDF page with basic font and position info.
/// Coordinates are in the page's native user-space units as emitted by content stream Tm/Td.
/// </summary>
public sealed partial class PdfTextSpan {
    /// <summary>Text content of the span.</summary>
    public string Text { get; }
    /// <summary>Immutable evidence describing the mapping used for this native text run.</summary>
    public PdfTextDecodingEvidence DecodingEvidence { get; private set; } = PdfTextDecodingEvidence.Unknown;
    internal void SetDecodingEvidence(PdfTextDecodingEvidence evidence) => DecodingEvidence = evidence;
    /// <summary>Font resource name from the page resources (e.g., F1).</summary>
    public string FontResource => _font.Value.Resource;
    /// <summary>PDF base font name resolved from the active resource dictionary, when available.</summary>
    public string? BaseFont => _font.Value.BaseFont;
    /// <summary>Font descriptor weight from 1 through 1000, when declared by the PDF.</summary>
    public int? FontWeight => _font.Value.Weight;
    /// <summary>Raw PDF font descriptor flags, when declared by the PDF.</summary>
    public int? FontDescriptorFlags => _font.Value.DescriptorFlags;
    /// <summary>True when declared weight or legacy font-name evidence identifies a bold face.</summary>
    public bool IsBold => PdfFontStyleEvidence.IsBold(BaseFont, FontWeight);
    /// <summary>True when descriptor flags or legacy font-name evidence identifies an italic face.</summary>
    public bool IsItalic => PdfFontStyleEvidence.IsItalic(BaseFont, FontDescriptorFlags);
    /// <summary>Font size in points.</summary>
    public double FontSize { get; private set; }
    /// <summary>X position (points) in page user space.</summary>
    public double X { get; }
    /// <summary>Y position (points) in page user space.</summary>
    public double Y { get; }
    /// <summary>Advance width in user space for this span (includes spacing and hscale).</summary>
    public double Advance { get; }
    // Replacement layout, outline-stroke and logical-drawing evidence is set on few spans, so it
    // lives in a side object that most spans never allocate.
    private sealed class RareState {
        internal double? LogicalLayoutAdvance;
        internal double? LogicalLayoutBaselineOffset;
        internal double VisibleStrokePadding;
        internal (OfficeColor Color, double Width, IReadOnlyList<double>? DashPattern, double DashOffset, OfficeStrokeLineCap Cap, OfficeStrokeLineJoin Join, double MiterLimit)? OutlineStroke;
        internal string? SourceActualText;
        internal string? LogicalDrawingText;
        internal IReadOnlyList<string>? LogicalGlyphTexts;
        internal double[]? LeadingTrimmedCharacterBoundaries;
        internal double[]? SpacedPaintedGlyphCenters;

        internal RareState Clone() => (RareState)MemberwiseClone();
    }

    private RareState? _rare;
    private RareState Rare => _rare ??= new RareState();

    private double? StoredLogicalLayoutAdvance {
        get => _rare?.LogicalLayoutAdvance;
        set { if (value.HasValue || _rare != null) Rare.LogicalLayoutAdvance = value; }
    }

    private double? StoredLogicalLayoutBaselineOffset {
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
    internal void SetLogicalLayoutBaselineOffset(double offset) => StoredLogicalLayoutBaselineOffset = offset;
    internal double LogicalLayoutX => !StoredLogicalLayoutBaselineOffset.HasValue ? X
        : X - Math.Sin(RotationDegrees * Math.PI / 180D) * StoredLogicalLayoutBaselineOffset.Value;
    internal double LogicalLayoutY => !StoredLogicalLayoutBaselineOffset.HasValue ? Y
        : Y + Math.Cos(RotationDegrees * Math.PI / 180D) * StoredLogicalLayoutBaselineOffset.Value;
    /// <summary>Fill color used for visual text rendering, when it could be read from the content stream.</summary>
    public OfficeColor? Color => _color?.Value;

    // A positioned glyph can be its own span, and neighbouring spans nearly always share their paint and
    // clip. Those values are held in shared immutable boxes instead of inline in every span.
    private readonly SharedValue<OfficeColor>? _color;
    /// <summary>True when the text span should be painted during visual rendering.</summary>
    public bool IsVisible { get; }
    /// <summary>Baseline rotation in PDF user-space degrees, where positive angles are counter-clockwise.</summary>
    public double RotationDegrees { get; }
    /// <summary>Active content-stream-scoped marked-content identifier from a tagged PDF, when present.</summary>
    public int? MarkedContentId { get; }
    /// <summary>Form XObject or other content-stream object owning the MCID, or null for page content.</summary>
    public int? ContentStreamObjectNumber { get; }
    /// <summary>Optional visual clipping path in page top-left coordinates.</summary>
    internal PdfPageClipPath? ClipPath => _clipPath?.Value;
    private readonly SharedValue<PdfPageClipPath>? _clipPath;
    internal string? DrawingFontFamily => _font.Value.DrawingFamily;
    // Every span of one font repeats these, so they share one box like paint and clip.
    private SharedValue<FontIdentity> _font;
    internal double PaintOrder { get; }
    internal PdfContentOrderKey? ContentOrderKey { get; }
    /// <summary>Identifies this span among all spans, for run sets and maps that index spans by number.</summary>
    internal long RunId { get; private set; }
    // Source-run occurrence within a text-show operator, assigned by encoded-glyph reading.
    internal int GlyphSourceRunOrdinal { get; set; }
    internal PdfContentOrderKey? TextObjectOrderKey { get; }
    internal int LogicalLineBreaksBefore { get; }
    internal bool LogicalLeadingSpace { get; }
    internal bool LogicalTrailingSpace { get; }
    internal IReadOnlyList<int>? EmbeddedLineBreakCounts { get; }
    internal IReadOnlyList<double>? CharacterAdvances { get; }
    // Measured offsets from X for logical characters that follow trimmed painted whitespace.
    internal double[]? LeadingTrimmedCharacterBoundaries {
        get => _rare?.LeadingTrimmedCharacterBoundaries;
        set { if (value != null || _rare != null) Rare.LeadingTrimmedCharacterBoundaries = value; }
    }
    internal double[]? SpacedPaintedGlyphCenters {
        get => _rare?.SpacedPaintedGlyphCenters;
        set { if (value != null || _rare != null) Rare.SpacedPaintedGlyphCenters = value; }
    }
    internal IReadOnlyList<int>? GlyphCharacterLengths { get; }
    internal IReadOnlyList<byte[]>? GlyphBytes { get; }
    internal IReadOnlyList<double>? GlyphPaintedAdvances { get; }
    internal double CharacterAdvanceDirection { get; }
    /// <summary>PDF text rendering mode active for this span (0 through 7).</summary>
    public int TextRenderingMode { get; }
    // A fallback solid color does not establish the contrast of unresolved PDF paint.
    internal bool HasUnresolvedPaint { get; private set; }
    // Color describes one channel; fill-and-stroke text can retain a visible second channel.
    internal bool HasAdditionalVisiblePaint { get; private set; }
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
    internal bool CanRestamp { get; private set; }
    internal bool CanScaleAggregateAdvance { get; }
    internal double RestampFontSize { get; }
    internal string RestampText { get; }
    // Authored Tf size remains in text space when layout clones expose a page-space FontSize.
    internal double TextSpaceFontSize { get; private set; }
    internal Matrix2D? TextToPageTransform => _hasTextToPageTransform ? _textToPageTransform : null;

    /// <summary>
    /// Page-space lengths of the text unit along and across the baseline, or 1 without a transform. Layout asks for
    /// them several times per span, so they are read from the stored matrix without copying it into a nullable.
    /// </summary>
    internal void GetTextToPageScales(out double alongScale, out double normalScale) {
        alongScale = 1D;
        normalScale = 1D;
        if (!_hasTextToPageTransform) return;
        alongScale = Math.Sqrt(_textToPageTransform.A * _textToPageTransform.A + _textToPageTransform.B * _textToPageTransform.B);
        normalScale = Math.Abs(_textToPageTransform.A * _textToPageTransform.D - _textToPageTransform.B * _textToPageTransform.C) / alongScale;
    }
    // Unlike paint and clip, the transform differs for each positioned glyph. Kept without Nullable<T>
    // so its flag packs with the other flags instead of padding a separate eight bytes.
    private readonly Matrix2D _textToPageTransform;
    private readonly bool _hasTextToPageTransform;
    internal string? VisualPaintIdentity { get; }
    /// <summary>True when marked-content ActualText replaced the logical text.</summary>
    public bool HasActualText { get; }
    private bool _hasExactActualTextGlyphMapping;
    /// <summary>A closed inline scope proved that ActualText repeats this run's original decoded paint.</summary>
    internal bool HasExactActualTextGlyphMapping => _hasExactActualTextGlyphMapping &&
        string.Equals(SourceActualText, Text, StringComparison.Ordinal) && string.Equals(RestampText, Text, StringComparison.Ordinal);
    /// <summary>Records the parser's completed scope proof; glyph arrays are validated separately.</summary>
    internal void MarkExactActualTextGlyphMapping() => _hasExactActualTextGlyphMapping = true;
    internal string? SourceActualText {
        get => _rare?.SourceActualText;
        private set { if (value != null || _rare != null) Rare.SourceActualText = value; }
    }
    internal void SetSourceActualText(string text) => SourceActualText = text;
    internal bool IsType3Font { get; }
    internal bool GlyphSequenceProgressesLeftToRight { get; }
    internal bool IsPaintedGlyphProjection { get; private set; }
    internal string? LogicalDrawingText {
        get => _rare?.LogicalDrawingText;
        private set { if (value != null || _rare != null) Rare.LogicalDrawingText = value; }
    }
    internal void SetLogicalDrawingText(string text) => LogicalDrawingText = text;
    internal IReadOnlyList<string>? LogicalGlyphTexts {
        get => _rare?.LogicalGlyphTexts;
        private set { if (value != null || _rare != null) Rare.LogicalGlyphTexts = value; }
    }
    internal void SetLogicalGlyphTexts(IReadOnlyList<string> texts) => LogicalGlyphTexts = texts;
    internal void MarkPaintedGlyphProjection() => IsPaintedGlyphProjection = true;
    // Word spacing was set but the run has no space code for it to move, so its glyphs sit at their scaled
    // aggregate positions even though CanScaleAggregateAdvance is false.
    internal bool HasUnusedWordSpacing { get; private set; }
    internal void MarkUnusedWordSpacing() => HasUnusedWordSpacing = true;
    /// <summary>True when the positions of the span's glyphs follow from its advance.</summary>
    internal bool CanLocateGlyphsByAggregateAdvance => CanScaleAggregateAdvance || HasUnusedWordSpacing;
    /// <summary>True when this span came from PDF content explicitly marked as an /Artifact.</summary>
    public bool IsArtifactContent { get; }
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
        PdfFontResource? drawingFontSource = null) {
        if (fontWeight.HasValue && (fontWeight.Value < 1 || fontWeight.Value > 1000)) {
            throw new ArgumentOutOfRangeException(nameof(fontWeight));
        }
        if (fontDescriptorFlags < 0) throw new ArgumentOutOfRangeException(nameof(fontDescriptorFlags));
        RunId = PdfRunIds.Next();
        Text = text;
        _font = SharedValue<FontIdentity>.Get(
            new FontIdentity(fontResource, baseFont, fontWeight, fontDescriptorFlags, drawingFontFamily, drawingFontSource), SameFont);
        FontSize = fontSize;
        TextSpaceFontSize = fontSize;
        X = x;
        Y = y;
        Advance = advance;
        _color = color is OfficeColor paint ? SharedValue<OfficeColor>.Get(paint, SameColor) : null;
        IsVisible = isVisible;
        RotationDegrees = rotationDegrees;
        MarkedContentId = markedContentId;
        ContentStreamObjectNumber = contentStreamObjectNumber;
        _clipPath = clipPath is PdfPageClipPath clip
            ? SharedValue<PdfPageClipPath>.Get(clip, SameClipPath, retain: (clip.Commands?.Count ?? 0) <= MaximumRetainedClipCommands)
            : null;
        PaintOrder = paintOrder;
        LogicalLineBreaksBefore = logicalLineBreaksBefore;
        LogicalLeadingSpace = logicalLeadingSpace;
        LogicalTrailingSpace = logicalTrailingSpace;
        EmbeddedLineBreakCounts = embeddedLineBreakCounts;
        ContentOrderKey = contentOrderKey;
        TextObjectOrderKey = textObjectOrderKey;
        // Spans never write their evidence arrays after construction. A caller that passes arrays it built for
        // this span, or another span's snapshots, hands them over; anything else is copied.
        CharacterAdvances = Snapshot(characterAdvances, adoptEvidenceArrays);
        GlyphCharacterLengths = SnapshotGlyphCharacterLengths(glyphCharacterLengths, adoptEvidenceArrays);
        // Glyph codes are fresh per decoded glyph and never written after decoding, so spans share them.
        GlyphBytes = Snapshot(glyphBytes, adoptEvidenceArrays);
        GlyphPaintedAdvances = Snapshot(glyphPaintedAdvances, adoptEvidenceArrays);
        CharacterAdvanceDirection = characterAdvanceDirection;
        TextRenderingMode = textRenderingMode;
        CanRestamp = canRestamp;
        CanScaleAggregateAdvance = canScaleAggregateAdvance;
        RestampFontSize = restampFontSize ?? fontSize;
        RestampText = restampText ?? text;
        if (textToPageTransform is Matrix2D transform) {
            _textToPageTransform = transform;
            _hasTextToPageTransform = true;
        }
        VisualPaintIdentity = visualPaintIdentity;
        HasActualText = hasActualText;
        IsType3Font = isType3Font;
        GlyphSequenceProgressesLeftToRight = glyphSequenceProgressesLeftToRight;
        IsArtifactContent = isArtifactContent;
    }

    private static T[]? Snapshot<T>(IReadOnlyList<T>? values, bool adopt) =>
        values is null ? null : adopt && values is T[] array ? array : values.ToArray();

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

    private bool _completeTextProjectionSuppressed;

    private static readonly Func<OfficeColor, OfficeColor, bool> SameColor = static (left, right) => left.Equals(right);
    // The last shared clip stays reachable from the thread after its spans are gone, so only small clips are kept.
    private const int MaximumRetainedClipCommands = 64;
    private static readonly Func<PdfPageClipPath, PdfPageClipPath, bool> SameClipPath = static (left, right) => left.IsIdenticalTo(right);
    private static readonly Func<FontIdentity, FontIdentity, bool> SameFont = static (left, right) =>
        string.Equals(left.Resource, right.Resource, StringComparison.Ordinal) &&
        string.Equals(left.BaseFont, right.BaseFont, StringComparison.Ordinal) &&
        left.Weight == right.Weight &&
        left.DescriptorFlags == right.DescriptorFlags &&
        (left.DrawingFamilySource is not null || right.DrawingFamilySource is not null
            ? ReferenceEquals(left.DrawingFamilySource, right.DrawingFamilySource)
            : string.Equals(left.DrawingFamily, right.DrawingFamily, StringComparison.Ordinal));

    private readonly struct FontIdentity {
        private readonly string? _drawingFamily;

        internal FontIdentity(string resource, string? baseFont, int? weight, int? descriptorFlags, string? drawingFamily,
            PdfFontResource? drawingFamilySource = null) {
            Resource = resource;
            BaseFont = baseFont;
            Weight = weight;
            DescriptorFlags = descriptorFlags;
            _drawingFamily = drawingFamily;
            DrawingFamilySource = drawingFamilySource;
        }

        internal string Resource { get; }
        internal string? BaseFont { get; }
        internal int? Weight { get; }
        internal int? DescriptorFlags { get; }
        // The family of an embedded program hashes the program, so a span made from a font reads it only on demand.
        internal string? DrawingFamily => DrawingFamilySource is PdfFontResource source ? source.DrawingFontFamily : _drawingFamily;
        internal PdfFontResource? DrawingFamilySource { get; }
    }

    /// <summary>
    /// An immutable box shared by spans whose value is identical. Each thread reuses the box it made last,
    /// which covers runs of spans painted in one state without a lookup table. The thread holds that box weakly:
    /// a font identity can reference its document's objects, which must not outlive the spans that use them.
    /// </summary>
    private sealed class SharedValue<T> where T : struct {
        [ThreadStatic] private static WeakReference<SharedValue<T>>? _last;

        private SharedValue(T value) => Value = value;

        internal T Value { get; }

        internal static SharedValue<T> Get(T value, Func<T, T, bool> same, bool retain = true) {
            WeakReference<SharedValue<T>>? lastReference = _last;
            if (lastReference is not null && lastReference.TryGetTarget(out SharedValue<T>? last) && last is not null && same(last.Value, value)) return last;
            var box = new SharedValue<T>(value);
            if (retain) {
                if (lastReference is null) _last = new WeakReference<SharedValue<T>>(box);
                else lastReference.SetTarget(box);
            }

            return box;
        }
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
        ContentOrderKey, CharacterAdvances, TextRenderingMode, CanRestamp, RestampFontSize, RestampText, CanScaleAggregateAdvance, MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, TextToPageTransform, VisualPaintIdentity, GlyphCharacterLengths, GlyphBytes, GlyphPaintedAdvances, CharacterAdvanceDirection, HasActualText, IsType3Font, GlyphSequenceProgressesLeftToRight, IsArtifactContent, FontWeight, FontDescriptorFlags, EmbeddedLineBreakCounts, adoptEvidenceArrays: true) { _font = _font, HasUnusedWordSpacing = HasUnusedWordSpacing, DecodingEvidence = DecodingEvidence, TextSpaceFontSize = TextSpaceFontSize, _completeTextProjectionSuppressed = this._completeTextProjectionSuppressed, StoredLogicalLayoutAdvance = this.StoredLogicalLayoutAdvance, StoredLogicalLayoutBaselineOffset = this.StoredLogicalLayoutBaselineOffset, LogicalDrawingText = LogicalDrawingText, LogicalGlyphTexts = LogicalGlyphTexts, LeadingTrimmedCharacterBoundaries = LeadingTrimmedCharacterBoundaries, SpacedPaintedGlyphCenters = SpacedPaintedGlyphCenters, HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection, SourceActualText = SourceActualText, _hasExactActualTextGlyphMapping = _hasExactActualTextGlyphMapping };

    internal PdfTextSpan WithVisualFontSize(double fontSize) {
        PdfTextSpan copy = CloneSharingGlyphEvidence();
        copy.FontSize = fontSize;
        return copy;
    }

    /// <summary>Replaces displayed text with its painted form while retaining editable logical text.</summary>
    internal PdfTextSpan WithVisualText(string text) => new PdfTextSpan(
        text, FontResource, FontSize, X, Y, Advance, Color, IsVisible, RotationDegrees, BaseFont, ClipPath,
        PaintOrder, null, LogicalLineBreaksBefore, LogicalLeadingSpace, LogicalTrailingSpace,
        ContentOrderKey, CharacterAdvances, TextRenderingMode, CanRestamp, RestampFontSize, RestampText, CanScaleAggregateAdvance, MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, TextToPageTransform, VisualPaintIdentity, GlyphCharacterLengths, GlyphBytes, GlyphPaintedAdvances, CharacterAdvanceDirection, HasActualText, IsType3Font, GlyphSequenceProgressesLeftToRight, IsArtifactContent, FontWeight, FontDescriptorFlags, text.Length == Text.Length ? EmbeddedLineBreakCounts : null, adoptEvidenceArrays: true) { _font = _font, HasUnusedWordSpacing = HasUnusedWordSpacing, DecodingEvidence = DecodingEvidence, TextSpaceFontSize = TextSpaceFontSize, _completeTextProjectionSuppressed = this._completeTextProjectionSuppressed, StoredLogicalLayoutAdvance = this.StoredLogicalLayoutAdvance, StoredLogicalLayoutBaselineOffset = this.StoredLogicalLayoutBaselineOffset, LogicalDrawingText = LogicalDrawingText ?? Text, LogicalGlyphTexts = text.Length == Text.Length ? LogicalGlyphTexts : null, LeadingTrimmedCharacterBoundaries = text == Text ? LeadingTrimmedCharacterBoundaries : null, SpacedPaintedGlyphCenters = text == Text ? SpacedPaintedGlyphCenters : null, HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection, SourceActualText = SourceActualText, _hasExactActualTextGlyphMapping = _hasExactActualTextGlyphMapping };

    /// <summary>
    /// Returns one painted glyph of this run at its own origin. The glyph advance is its painted
    /// width, so the slice can be scaled to its advance even when the run used character spacing.
    /// </summary>
    internal PdfTextSpan WithPaintedGlyph(int glyphIndex, int characterOffset, double x, double y,
        PdfPageClipPath? clipPath = null) {
        int characterLength = GlyphCharacterLengths![glyphIndex];
        string text = Text.Substring(characterOffset, characterLength);
        double paintedAdvance = GlyphPaintedAdvances![glyphIndex];
        Matrix2D? glyphTransform = TextToPageTransform is Matrix2D matrix
            ? new Matrix2D(matrix.A, matrix.B, matrix.C, matrix.D, x, y) : null;
        var characterAdvances = new double[characterLength];
        for (int index = 0; index < characterLength; index++) characterAdvances[index] = CharacterAdvances![characterOffset + index];
        return new PdfTextSpan(
            text, FontResource, FontSize, x, y, paintedAdvance, Color, IsVisible, RotationDegrees, BaseFont, clipPath ?? ClipPath,
            PaintOrder, null, 0, false, false,
            ContentOrderKey, characterAdvances, TextRenderingMode, false, RestampFontSize, text, true, MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, glyphTransform, VisualPaintIdentity,
            new[] { characterLength }, GlyphBytes is null ? null : new[] { GlyphBytes[glyphIndex] }, new[] { paintedAdvance }, CharacterAdvanceDirection, HasActualText, IsType3Font, false, IsArtifactContent, FontWeight, FontDescriptorFlags, adoptEvidenceArrays: true) {
            _font = _font, HasUnusedWordSpacing = HasUnusedWordSpacing, DecodingEvidence = DecodingEvidence, TextSpaceFontSize = TextSpaceFontSize, _completeTextProjectionSuppressed = this._completeTextProjectionSuppressed,
            LogicalDrawingText = LogicalGlyphTexts is { } logicalGlyphs ? logicalGlyphs[glyphIndex] : LogicalDrawingText?.Length == Text.Length
                ? LogicalDrawingText.Substring(characterOffset, characterLength)
                : GlyphCharacterLengths!.Count == 1 ? LogicalDrawingText : null,
            LogicalGlyphTexts = LogicalGlyphTexts is { } glyphTexts ? new[] { glyphTexts[glyphIndex] } : null,
            HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection,
            SourceActualText = GlyphCharacterLengths!.Count == 1 ? SourceActualText : null,
            _hasExactActualTextGlyphMapping = _hasExactActualTextGlyphMapping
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
            ContentOrderKey, advances, TextRenderingMode, CanRestamp, RestampFontSize, RestampText, CanScaleAggregateAdvance, MarkedContentId, ContentStreamObjectNumber, TextObjectOrderKey, TextToPageTransform, VisualPaintIdentity, new[] { glyphText.Length }, GlyphBytes, GlyphPaintedAdvances, CharacterAdvanceDirection, HasActualText, IsType3Font, GlyphSequenceProgressesLeftToRight, IsArtifactContent, FontWeight, FontDescriptorFlags, glyphText.Length == Text.Length ? EmbeddedLineBreakCounts : null, adoptEvidenceArrays: true) { _font = _font, HasUnusedWordSpacing = HasUnusedWordSpacing, DecodingEvidence = DecodingEvidence, TextSpaceFontSize = TextSpaceFontSize, _completeTextProjectionSuppressed = this._completeTextProjectionSuppressed, StoredLogicalLayoutAdvance = this.StoredLogicalLayoutAdvance, StoredLogicalLayoutBaselineOffset = this.StoredLogicalLayoutBaselineOffset, LogicalDrawingText = LogicalDrawingText ?? Text, LogicalGlyphTexts = LogicalGlyphTexts, HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection, SourceActualText = SourceActualText, _hasExactActualTextGlyphMapping = _hasExactActualTextGlyphMapping };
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
        GlyphSequenceProgressesLeftToRight, IsArtifactContent, FontWeight, FontDescriptorFlags, EmbeddedLineBreakCounts, adoptEvidenceArrays: true) {
        // The internal layout proxy has no source-space clip. Retain the original eligibility
        // decision so removing that coordinate-dependent clip cannot expose complete cell text.
        _font = _font, HasUnusedWordSpacing = HasUnusedWordSpacing, DecodingEvidence = DecodingEvidence, TextSpaceFontSize = TextSpaceFontSize,
        _completeTextProjectionSuppressed = !CanProjectCompleteText(sourcePageHeight),
        StoredLogicalLayoutAdvance = StoredLogicalLayoutAdvance,
        StoredLogicalLayoutBaselineOffset = StoredLogicalLayoutBaselineOffset,
        LogicalDrawingText = LogicalDrawingText,
        LogicalGlyphTexts = LogicalGlyphTexts,
        LeadingTrimmedCharacterBoundaries = LeadingTrimmedCharacterBoundaries, SpacedPaintedGlyphCenters = SpacedPaintedGlyphCenters,
        HasUnresolvedPaint = HasUnresolvedPaint, HasAdditionalVisiblePaint = HasAdditionalVisiblePaint, VisibleStrokePadding = VisibleStrokePadding, OutlineStroke = OutlineStroke, IsPaintedGlyphProjection = IsPaintedGlyphProjection,
        SourceActualText = SourceActualText, _hasExactActualTextGlyphMapping = _hasExactActualTextGlyphMapping
    };

    internal bool CanProjectCompleteText(double? pageHeight) {
        if (_completeTextProjectionSuppressed || !IsVisible || Color?.A <= 3 || string.IsNullOrEmpty(Text)) return false;
        if (!ClipPath.HasValue) return true;
        if (!pageHeight.HasValue || Math.Abs(RotationDegrees) > 0.01D) return false;

        PdfPageClipPath clip = ClipPath.Value;
        if (!clip.IsRectangle || !clip.IsExact || clip.ContainsTextClipping) return false;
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

    internal bool CanProjectCompleteText(PdfLogicalPage page) {
        return CanProjectCompleteText(page.Height) && IntersectsPageBoundary(page);
    }

    internal bool CanProjectPositionedHtmlText(PdfLogicalPage page) {
        if (!IsVisible || Color?.A <= 3 || string.IsNullOrEmpty(Text) ||
            !IntersectsPageBoundary(page)) return false;
        if (!ClipPath.HasValue) return !_completeTextProjectionSuppressed;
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

    internal bool IsCompletelyWithinPageBoundary(PdfLogicalPage page) {
        PdfPageBox? boundary = page.Geometry.EffectiveBox;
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
