using OfficeIMO.Drawing;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class TextContentParser {
    // Character spacing wider than this sets columns, not letters.
    private const double SeparatingCharacterSpacingEm = 1.5D;

    // Retained glyph codes are read-only evidence, so every one-byte code shares one array.
    private static readonly byte[][] SingleByteGlyphCodes = CreateSingleByteGlyphCodes();
    // Two-byte codes are filled in per leading byte on first use. Spans share glyph code arrays
    // and never write to them, so equal codes can share one array across runs and documents.
    private static readonly byte[]?[]?[] TwoByteGlyphCodes = new byte[]?[]?[256];

    internal static byte[] GetSharedGlyphCode(byte code) => SingleByteGlyphCodes[code];

    internal static byte[] GetSharedGlyphCode(byte first, byte second) {
        byte[]?[] row = System.Threading.Volatile.Read(ref TwoByteGlyphCodes[first])
            ?? System.Threading.Interlocked.CompareExchange(ref TwoByteGlyphCodes[first], new byte[]?[256], null)
            ?? TwoByteGlyphCodes[first]!;
        byte[]? code = System.Threading.Volatile.Read(ref row[second]);
        if (code is not null) return code;
        code = new byte[] { first, second };
        return System.Threading.Interlocked.CompareExchange(ref row[second], code, null) ?? code;
    }

    private static byte[][] CreateSingleByteGlyphCodes() {
        var codes = new byte[256][];
        for (int code = 0; code < codes.Length; code++) codes[code] = new[] { (byte)code };
        return codes;
    }

    [Flags]
    private enum PersistentGraphicsStateFlags {
        None = 0,
        FillColor = 1,
        StrokeColor = 2,
        Transform = 4,
        LineWidth = 8,
        LineCap = 16,
        LineJoin = 32,
        MiterLimit = 64,
        Dash = 128,
        RenderingIntent = 256,
        Flatness = 512,
        ExtendedState = 1024,
        TextFont = 2048,
        TextCharacterSpacing = 4096,
        TextWordSpacing = 8192,
        TextHorizontalScale = 16384,
        TextLeading = 32768,
        TextRenderingMode = 65536,
        TextRise = 131072
    }

    private sealed class PendingPersistentTextState {
        internal PendingPersistentTextState(int firstSpanIndex, int spanCount, int graphicsDepth, PersistentGraphicsStateFlags flags) {
            FirstSpanIndex = firstSpanIndex;
            SpanCount = spanCount;
            GraphicsDepth = graphicsDepth;
            Flags = flags;
        }
        internal int FirstSpanIndex { get; }
        internal int SpanCount { get; }
        internal int GraphicsDepth { get; }
        internal PersistentGraphicsStateFlags Flags { get; set; }
    }

    // A graphics state is several hundred bytes. Restoring reads it in place, where Stack<T>.Pop
    // would copy the whole state out and again into the caller for every Q operator.
    private sealed class TextGraphicsStateStack {
        private TextGraphicsState[] _items = new TextGraphicsState[8];

        internal int Count { get; private set; }

        internal void Push(in TextGraphicsState state) {
            if (Count == _items.Length) Array.Resize(ref _items, _items.Length * 2);
            _items[Count++] = state;
        }

        internal ref readonly TextGraphicsState Top => ref _items[Count - 1];

        internal void DiscardTop() => _items[--Count] = default;

        internal bool IsSmall => _items.Length <= 32;

        internal void Clear() {
            Array.Clear(_items, 0, Count);
            Count = 0;
        }
    }

    private readonly struct TextGraphicsState {
        public Matrix2D Ctm { get; }
        public string Font { get; }
        public double Size { get; }
        public double Leading { get; }
        public double CharSpacing { get; }
        public double WordSpacing { get; }
        public double HScale { get; }
        public double TextRise { get; }
        public OfficeColor FillColor { get; }
        public PdfPageColorSpace FillColorSpace { get; }
        public OfficeColor StrokeColor { get; }
        public PdfPageColorSpace StrokeColorSpace { get; }
        public double? FillOpacity { get; }
        public double? StrokeOpacity { get; }
        public int TextRenderingMode { get; }
        public PdfPageClipPath? ClipPath { get; }
        public OfficeBlendMode BlendMode { get; }
        public bool HasSoftMask { get; }
        public bool HasUnsupportedEffect { get; }
        public bool FillColorResolved { get; }
        public bool StrokeColorResolved { get; }
        public OfficeIccRenderingIntent RenderingIntent { get; }
        public PdfPaintColorSelection? FillColorSelection { get; }
        public PdfPaintColorSelection? StrokeColorSelection { get; }
        public double StrokeWidth { get; }
        public int StrokeLineCap { get; }
        public int StrokeLineJoin { get; }
        public double MiterLimit { get; }
        public string StrokeDashIdentity { get; }

        public TextGraphicsState(Matrix2D ctm, string font, double size, double leading, double charSpacing, double wordSpacing, double hScale, double textRise, OfficeColor fillColor, PdfPageColorSpace fillColorSpace, OfficeColor strokeColor, PdfPageColorSpace strokeColorSpace, double? fillOpacity, double? strokeOpacity, int textRenderingMode, PdfPageClipPath? clipPath, OfficeBlendMode blendMode = OfficeBlendMode.Normal, bool hasSoftMask = false, bool hasUnsupportedEffect = false, bool fillColorResolved = true, OfficeIccRenderingIntent renderingIntent = OfficeIccRenderingIntent.RelativeColorimetric, PdfPaintColorSelection? fillColorSelection = null, PdfPaintColorSelection? strokeColorSelection = null, double strokeWidth = 1D, int strokeLineCap = 0, int strokeLineJoin = 0, double miterLimit = 10D, string strokeDashIdentity = "[]:0", bool strokeColorResolved = true) {
            Ctm = ctm;
            Font = font;
            Size = size;
            Leading = leading;
            CharSpacing = charSpacing;
            WordSpacing = wordSpacing;
            HScale = hScale;
            TextRise = textRise;
            FillColor = fillColor;
            FillColorSpace = fillColorSpace;
            StrokeColor = strokeColor;
            StrokeColorSpace = strokeColorSpace;
            FillOpacity = fillOpacity;
            StrokeOpacity = strokeOpacity;
            TextRenderingMode = textRenderingMode;
            ClipPath = clipPath;
            BlendMode = blendMode;
            HasSoftMask = hasSoftMask;
            HasUnsupportedEffect = hasUnsupportedEffect;
            FillColorResolved = fillColorResolved;
            StrokeColorResolved = strokeColorResolved;
            RenderingIntent = renderingIntent;
            FillColorSelection = fillColorSelection;
            StrokeColorSelection = strokeColorSelection;
            StrokeWidth = strokeWidth;
            StrokeLineCap = strokeLineCap;
            StrokeLineJoin = strokeLineJoin;
            MiterLimit = miterLimit;
            StrokeDashIdentity = strokeDashIdentity;
        }
    }

    internal readonly struct ActualTextValue {
        private readonly string? _text;
        private readonly byte[]? _bytes;

        public ActualTextValue(string text) {
            _text = text;
            _bytes = null;
        }

        public ActualTextValue(byte[] bytes) {
            _text = null;
            _bytes = bytes;
        }

        public string Decode(TextOutputBudget budget) {
            if (_bytes != null) {
                budget.EnsureActualTextMayFit(PdfTextString.GetDecodedCharacterCount(_bytes));
                return PdfGlyphClusters.SplitLamAlef(PdfTextString.Decode(_bytes));
            }

            string text = _text ?? string.Empty;
            budget.EnsureActualTextMayFit(text.Length);
            return text;
        }

        /// <summary>Decodes a text of at most this many characters, or returns null for a longer one.</summary>
        internal string? DecodeUpTo(int maximumCharacters) =>
            (_bytes != null ? PdfTextString.GetDecodedCharacterCount(_bytes) : _text?.Length ?? 0) > maximumCharacters ? null
                : _bytes != null ? PdfGlyphClusters.SplitLamAlef(PdfTextString.Decode(_bytes)) : _text ?? string.Empty;
    }

    internal sealed partial class MarkedContentState {
        private readonly ActualTextValue? _actualText;
        public bool HasActualText { get; }
        public bool IsArtifact { get; }
        /// <summary>Whether the content stands for the hyphen that divides a word at the end of a line.</summary>
        internal bool IsSoftHyphen { get; }
        public bool IsHidden { get; }
        public int? Mcid { get; }
        public bool HasMcid => Mcid.HasValue;
        public bool IsOptionalContent { get; }
        public bool ActualTextEmitted { get; set; }

        public MarkedContentState(ActualTextValue? actualText, bool isArtifact, bool isHidden, int? mcid = null, bool isOptionalContent = false,
            bool preserveAnchorGeometry = false, bool allowExactGlyphMapping = false) {
            _actualText = actualText;
            HasActualText = actualText.HasValue;
            IsSoftHyphen = actualText?.DecodeUpTo(1) == "\u00AD";
            _allowExactGlyphMapping = allowExactGlyphMapping;
            IsArtifact = isArtifact;
            IsHidden = isHidden;
            Mcid = mcid;
            IsOptionalContent = isOptionalContent;
            PreserveAnchorGeometry = preserveAnchorGeometry;
        }

        public string DecodeActualText(TextOutputBudget budget) =>
            _actualText?.Decode(budget) ?? string.Empty;

        // Replacement layout and drawing evidence is tracked only by scopes that use it; most
        // marked content (MCID and artifact scopes) never touches it, so it lives in a side object.
        private ActualTextLayoutState? _layout;
        private ActualTextLayoutState L => _layout ??= new ActualTextLayoutState();

        private sealed class ActualTextLayoutState {
            internal List<PdfTextSpan>? _invisibleAnchorOwner;
            internal int _invisibleAnchorIndex;
            internal List<PdfTextSpan>? _logicalLayoutOwner;
            internal int _logicalLayoutIndex;
            internal string? _logicalLayoutText;
            internal int _logicalPaintCharacters;
            internal bool _logicalPaintSkipsSpaces;
            internal bool _logicalPaintRejected;
            internal bool _hasLogicalPaint;
            internal string? _logicalPaintFont;
            internal double _logicalPaintSize;
            internal int? _logicalPaintStream;
            internal Matrix2D _logicalPaintTransform;
            internal PdfPageClipPath? _logicalPaintClip;
            internal double _logicalPaintX, _logicalPaintY, _logicalPaintAlongX, _logicalPaintAlongY;
            internal double _logicalPaintLastOrigin, _logicalPaintExtent;

            internal List<PdfTextSpan>? _logicalBaselineOwner;
            internal int _logicalBaselineIndex;
            internal bool _logicalBaselineRejected, _logicalBaselineStarted, _logicalBaselineHasBase;
            internal int? _logicalBaselineStream;
            internal string? _logicalBaselineFont;
            internal double _logicalBaselineSize, _logicalBaselineX, _logicalBaselineY;
            internal double _logicalBaselineAlongX, _logicalBaselineAlongY;
            internal double _logicalBaselineBaseNormal, _logicalBaselineLastBaseOrigin, _logicalBaselineStart, _logicalBaselineEnd;
            internal Matrix2D _logicalBaselineTransform;
            internal PdfPageClipPath? _logicalBaselineClip;

            internal string? _decodedActualText;
            internal bool _actualTextCharged;
            internal PdfContentOrderKey? _drawingStart;
            internal MarkedContentState? _drawingParent;
            internal bool _drawingHidden;
            internal bool _hasDrawingPaint;
            internal bool _hasDrawingAnchor;
            internal bool HasVisibleDrawingText;
            internal bool _hasRightToLeftDrawingText;
            internal System.Text.StringBuilder? _drawingText;
            internal double DrawingAnchorX;
            internal double DrawingAnchorY;
        }
    }

    internal sealed class TextOutputBudget {
        private readonly int _maxActualTextCharacters;
        private readonly int _maxDecodedTextCharacters;
        private readonly string _actualTextLimitName;
        private readonly string _decodedTextLimitName;
        private long _actualTextCharacters;
        private long _decodedTextCharacters;

        internal TextOutputBudget(int maxActualTextCharacters, int maxDecodedTextCharacters,
            string actualTextLimitName = nameof(PdfReadLimits.MaxActualTextCharacters),
            string decodedTextLimitName = nameof(PdfReadLimits.MaxDecodedTextCharacters)) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxActualTextCharacters);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDecodedTextCharacters);
            _maxActualTextCharacters = maxActualTextCharacters;
            _maxDecodedTextCharacters = maxDecodedTextCharacters;
            _actualTextLimitName = actualTextLimitName;
            _decodedTextLimitName = decodedTextLimitName;
        }

        internal string DecodedTextLimitName => _decodedTextLimitName;
        internal int MaxDecodedTextCharacters => _maxDecodedTextCharacters;

        internal void ChargeActualText(int characters) {
            long next = _actualTextCharacters + characters;
            if (next > _maxActualTextCharacters) {
                throw PdfReadLimit.Exceeded(_actualTextLimitName, _maxActualTextCharacters, next);
            }

            _actualTextCharacters = next;
        }

        internal void EnsureActualTextMayFit(int characters) {
            long next = _actualTextCharacters + characters;
            if (next > _maxActualTextCharacters) {
                throw PdfReadLimit.Exceeded(_actualTextLimitName, _maxActualTextCharacters, next);
            }
        }

        internal void ChargeDecodedText(int characters) {
            long next = _decodedTextCharacters + characters;
            if (next > _maxDecodedTextCharacters) {
                throw PdfReadLimit.Exceeded(_decodedTextLimitName, _maxDecodedTextCharacters, next);
            }

            _decodedTextCharacters = next;
        }

        internal void ThrowDecodedTextLimitExceeded() =>
            throw PdfReadLimit.Exceeded(
                _decodedTextLimitName,
                _maxDecodedTextCharacters,
                (long)_maxDecodedTextCharacters + 1L);

        internal int GetDecodedTextBufferCapacity(int requestedCapacity) {
            return Math.Min(GetRemainingDecodedTextCharacters(), Math.Max(0, requestedCapacity));
        }

        internal int GetRemainingDecodedTextCharacters() {
            return (int)Math.Max(0L, _maxDecodedTextCharacters - _decodedTextCharacters);
        }
    }

    /// <summary>Collects form XObject invocations from operations supplied by a caller-owned tokenizer pass.</summary>
    internal sealed class FormInvocationCollector {
        private readonly Action<PdfContentOperation> _visit;

        internal FormInvocationCollector(List<FormInvocation> invocations, PdfContentOperands operands, Action<PdfContentOperation> visit) {
            Invocations = invocations;
            Operands = operands;
            _visit = visit;
        }

        internal List<FormInvocation> Invocations { get; }

        /// <summary>Operand buffer the state machine reads; a tokenizer may lend it directly.</summary>
        internal PdfContentOperands Operands { get; }

        /// <summary>Visits an operation whose operands are already in <see cref="Operands"/>.</summary>
        internal void VisitBorrowed(PdfContentOperation operation) => _visit(operation);

        /// <summary>Visits an operation from another visitor's pass, copying its operands first.</summary>
        internal void Visit(PdfContentOperation operation) {
            Operands.Clear();
            Operands.AddRange(operation.Operands);
            try {
                _visit(new PdfContentOperation(operation.Name, Operands, operation.OperatorOffset,
                    operation.InlineImage, operation.HasInvalidOperands));
            } finally {
                Operands.Clear();
            }
        }
    }

    internal readonly struct FormInvocation {
        public string Name { get; }
        public Matrix2D Transform { get; }
        public double PaintOrder { get; }
        public OfficeColor FillColor { get; }
        public PdfPageColorSpace FillColorSpace { get; }
        public OfficeColor StrokeColor { get; }
        public PdfPageColorSpace StrokeColorSpace { get; }
        public double? FillOpacity { get; }
        public double? StrokeOpacity { get; }
        public int TextRenderingMode { get; }
        public PdfPageClipPath? ClipPath { get; }
        public int SourceOperatorIndex { get; }
        public bool HasUnsupportedEffect { get; }
        public bool FillColorResolved { get; }
        public bool StrokeColorResolved { get; }
        public string StrokeDashIdentity { get; }
        public OfficeIccRenderingIntent RenderingIntent { get; }
        public PdfPaintColorSelection? FillColorSelection { get; }
        public PdfPaintColorSelection? StrokeColorSelection { get; }
        public PdfTextStateSnapshot TextState { get; }
        public bool IsArtifactContent { get; }
        public double StrokeWidth { get; }
        public int StrokeLineCap { get; }
        public int StrokeLineJoin { get; }
        public double MiterLimit { get; }

        public FormInvocation(
            string name,
            Matrix2D transform,
            double paintOrder = 0D,
            OfficeColor? fillColor = null,
            PdfPageColorSpace fillColorSpace = default,
            OfficeColor? strokeColor = null,
            PdfPageColorSpace strokeColorSpace = default,
            double? fillOpacity = null,
            double? strokeOpacity = null,
            int textRenderingMode = 0,
            PdfPageClipPath? clipPath = null,
            int sourceOperatorIndex = 0,
            bool hasUnsupportedEffect = false,
            bool fillColorResolved = true,
            OfficeIccRenderingIntent renderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
            PdfPaintColorSelection? fillColorSelection = null,
            PdfPaintColorSelection? strokeColorSelection = null,
            PdfTextStateSnapshot? textState = null,
            bool isArtifactContent = false, double strokeWidth = 1D, int strokeLineJoin = 0, double miterLimit = 10D, bool strokeColorResolved = true, string strokeDashIdentity = "[]:0", int strokeLineCap = 0) {
            Name = name;
            Transform = transform;
            PaintOrder = paintOrder;
            FillColor = fillColor ?? OfficeColor.Black;
            FillColorSpace = fillColorSpace;
            StrokeColor = strokeColor ?? OfficeColor.Black;
            StrokeColorSpace = strokeColorSpace;
            FillOpacity = fillOpacity;
            StrokeOpacity = strokeOpacity;
            TextRenderingMode = textRenderingMode;
            ClipPath = clipPath;
            SourceOperatorIndex = sourceOperatorIndex;
            HasUnsupportedEffect = hasUnsupportedEffect;
            FillColorResolved = fillColorResolved;
            StrokeColorResolved = strokeColorResolved;
            StrokeDashIdentity = strokeDashIdentity;
            RenderingIntent = renderingIntent;
            FillColorSelection = fillColorSelection;
            StrokeColorSelection = strokeColorSelection;
            TextState = textState ?? PdfTextStateSnapshot.Default.WithTextRenderingMode(textRenderingMode);
            IsArtifactContent = isArtifactContent;
            StrokeWidth = strokeWidth;
            StrokeLineCap = strokeLineCap;
            StrokeLineJoin = strokeLineJoin;
            MiterLimit = miterLimit;
        }
    }

    public static List<PdfTextSpan> Parse(
        PdfContentSource content,
        System.Func<string, byte[], string> decodeWithFont,
        System.Func<string, byte[], double> sumWidth1000ForFont,
        bool adjustKerningFromTJ = true,
        System.Func<string, byte[]?>? actualTextForProperty = null,
        System.Func<string, int?>? mcidForProperty = null,
        IReadOnlyDictionary<string, PdfPageGraphicsStateResource>? graphicsStates = null,
        IReadOnlyDictionary<string, PdfPageColorSpace>? colorSpaces = null,
        System.Func<string, string?>? baseFontForResource = null,
        System.Func<string, bool>? isType3FontResource = null,
        System.Func<string, string?>? drawingFontFamilyForResource = null,
        System.Func<string, PdfFontResource?>? drawingFontForResource = null,
        System.Func<string, int?>? fontWeightForResource = null,
        System.Func<string, int?>? fontDescriptorFlagsForResource = null,
        PdfPageOptionalContentVisibility? optionalContentVisibility = null,
        double pageHeight = 0D,
        double paintOrderBase = 0D,
        double paintOrderScale = 1D,
        double paintOrderOffset = 0D,
        OfficeColor? initialFillColor = null,
        PdfPageColorSpace initialFillColorSpace = default,
        OfficeColor? initialStrokeColor = null,
        PdfPageColorSpace initialStrokeColorSpace = default,
        double? initialFillOpacity = null,
        double? initialStrokeOpacity = null,
        int initialTextRenderingMode = 0,
        PdfPageClipPath? initialClipPath = null,
        bool useLogicalTextFilters = true,
        bool includeArtifactText = false,
        int maxOperations = PdfReadLimits.DefaultMaxContentOperations,
        int maxNestingDepth = PdfReadLimits.DefaultMaxContentNestingDepth,
        int maxOperands = PdfReadLimits.DefaultMaxContentOperands,
        int maxActualTextCharacters = PdfReadLimits.DefaultMaxActualTextCharacters,
        int maxDecodedTextCharacters = PdfReadLimits.DefaultMaxDecodedTextCharacters,
        TextOutputBudget? textOutputBudget = null,
        PdfTextClippingBudget? textClippingBudget = null,
        System.Func<string, byte[], int, string>? decodeWithFontWithinLimit = null,
        PdfContentOrderKey? contentOrderPrefix = null,
        int contentOrderOffset = 0,
        bool initialUnsupportedEffect = false,
        OfficeIccRenderingIntent initialRenderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfPaintColorSelection? initialFillColorSelection = null,
        PdfPaintColorSelection? initialStrokeColorSelection = null,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null,
        Func<string, int>? inlineImageComponentCount = null,
        Func<PdfArray, int>? inlineImageArrayComponentCount = null,
        int? contentStreamObjectNumber = null,
        Func<int, int?>? contentStreamObjectNumberAtOffset = null,
        bool initialArtifactContent = false,
        Action? cancellationCheck = null,
        PdfTextStateSnapshot? initialTextState = null,
        Action<int>? onTextSpan = null,
        Func<string, byte[], bool?>? isEmptyPaintedGlyphForResource = null,
        Func<string, byte[], string?>? visualEncodingForResource = null,
        double initialStrokeWidth = 1D, int initialStrokeLineJoin = 0, double initialMiterLimit = 10D,
        bool initialFillColorResolved = true, bool initialStrokeColorResolved = true, string initialStrokeDashIdentity = "[]:0",
        MarkedContentState? inheritedActualTextState = null,
        Action<int, MarkedContentState>? onActualTextForm = null,
        bool preserveGlyphText = false,
        bool ignoreActualText = false,
        bool requireMappedText = false,
        Func<string, byte[], PdfTextDecodingEvidence>? decodingEvidenceForResource = null,
        bool mergeKernedTextArrays = true,
        Action<DrawingScope>? onCompletedDrawingScope = null,
        Func<string, PdfFontResource?>? twoByteFontForResource = null,
        int initialStrokeLineCap = 0,
        Action<PdfUnsupportedTextMappingException, int?>? onUnmappableText = null,
        bool retainEditingEvidence = true,
        FormInvocationCollector? formInvocations = null,
        int maxGraphicsStateDepth = PdfReadLimits.DefaultMaxGraphicsStateDepth,
        Func<string, bool>? isForm = null,
        Action<string>? operatorVisitor = null,
        List<PdfTextSpan>? output = null,
        Func<string, bool>? isSimpleFontForResource = null,
        Action<double, string>? onArtifactText = null) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxActualTextCharacters);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDecodedTextCharacters);

        textOutputBudget ??= new TextOutputBudget(maxActualTextCharacters, maxDecodedTextCharacters);
        textClippingBudget ??= new PdfTextClippingBudget();

        // Plain string extraction never exposes encoded glyphs or paint identities.
        bool retainGlyphAndPaintEvidence = retainEditingEvidence || !useLogicalTextFilters;
        byte[]?[]? kernedRunBytes = null;
        double[]?[]? kernedRunKerning = null;
        // One text run is decoded at a time and spans copy what they keep, so every run of this
        // parse reuses the same glyph evidence lists and text buffer. Runs without glyph evidence
        // never add to the lists.
        ParseBuffers buffers = ParseBuffers.Rent();
        List<double> runAdvances = buffers.RunAdvances;
        List<int> runGlyphCharacterLengths = buffers.RunGlyphCharacterLengths;
        List<byte[]> runGlyphBytes = buffers.RunGlyphBytes;
        List<double> runGlyphPaintedAdvances = buffers.RunGlyphPaintedAdvances;
        List<string> runGlyphLogicalTexts = buffers.RunGlyphLogicalTexts;
        StringBuilder runText = buffers.RunText;
        // Decoders and width providers read probe and glyph codes without retaining them.
        byte[]? reusableSingleByteCode = null;
        byte[]? reusableTwoByteCode = null;
        // A font resource name selects the same decoder and width provider for the whole stream, so the text and
        // width of each one- or two-byte code are computed once per font instead of once per painted glyph.
        Dictionary<string, Dictionary<int, GlyphMemo>>? glyphMemos = null;
        string? glyphMemoFont = null;
        Dictionary<int, GlyphMemo>? glyphMemo = null;
        // A caller may collect into its own list. Span indexes below are absolute in that list, so earlier spans
        // are left alone.
        List<PdfTextSpan> spans = output ?? new List<PdfTextSpan>();
        int firstSpanIndex = spans.Count;
        PdfTextStateSnapshot startingTextState = initialTextState ?? PdfTextStateSnapshot.Default;
        // Text state
        bool inText = false;
        string font = startingTextState.FontResource;
        double size = startingTextState.FontSize;
        double leading = startingTextState.Leading;
        double charSpacing = startingTextState.CharacterSpacing;
        double wordSpacing = startingTextState.WordSpacing;
        double hScale = startingTextState.HorizontalScaling;
        double textRise = startingTextState.TextRise;
        OfficeColor fillColor = initialFillColor ?? OfficeColor.Black;
        PdfPageColorSpace fillColorSpace = initialFillColorSpace;
        OfficeColor strokeColor = initialStrokeColor ?? OfficeColor.Black;
        PdfPageColorSpace strokeColorSpace = initialStrokeColorSpace;
        double? fillOpacity = initialFillOpacity;
        double? strokeOpacity = initialStrokeOpacity;
        int textRenderingMode = ReadTextRenderingMode(initialTextState.HasValue
            ? startingTextState.TextRenderingMode
            : initialTextRenderingMode);
        PdfPageClipPath? clipPath = initialClipPath;
        OfficeBlendMode blendMode = OfficeBlendMode.Normal;
        bool hasSoftMask = false;
        bool hasUnsupportedEffect = initialUnsupportedEffect;
        bool fillColorResolved = initialFillColorResolved && initialFillColorSpace.Kind != PdfPageColorSpaceKind.Pattern;
        bool strokeColorResolved = initialStrokeColorResolved && initialStrokeColorSpace.Kind != PdfPageColorSpaceKind.Pattern;
        OfficeIccRenderingIntent renderingIntent = initialRenderingIntent;
        PdfPaintColorSelection? fillColorSelection = initialFillColorSelection;
        PdfPaintColorSelection? strokeColorSelection = initialStrokeColorSelection;
        double strokeWidth = initialStrokeWidth;
        int strokeLineCap = initialStrokeLineCap;
        int strokeLineJoin = initialStrokeLineJoin;
        double miterLimit = initialMiterLimit;
        string strokeDashIdentity = initialStrokeDashIdentity;
        Dictionary<(string Identity, double Scale), (IReadOnlyList<double>? Pattern, double Phase)>? outlineDashCache = null;
        // Consecutive spans usually share their paint state, so the identity text is formatted once per state.
        (int FillColor, int StrokeColor, (bool, long) FillOpacity, (bool, long) StrokeOpacity, OfficeBlendMode BlendMode, bool HasSoftMask,
            bool HasUnsupportedEffect, bool UsesStroke, long StrokeWidth, int StrokeLineCap, int StrokeLineJoin, long MiterLimit,
            string StrokeDash)? visualPaintIdentityKey = null;
        string visualPaintIdentity = string.Empty;
        string GetVisualPaintIdentity() {
            bool usesStroke = UsesStrokeTextPaint(textRenderingMode);
            var key = (PackColor(fillColor), PackColor(strokeColor), PackOptional(fillOpacity), PackOptional(strokeOpacity), blendMode, hasSoftMask,
                hasUnsupportedEffect, usesStroke, usesStroke ? BitConverter.DoubleToInt64Bits(strokeWidth) : 0L,
                usesStroke ? strokeLineCap : 0, usesStroke ? strokeLineJoin : 0, usesStroke ? BitConverter.DoubleToInt64Bits(miterLimit) : 0L,
                usesStroke ? strokeDashIdentity : string.Empty);
            if (visualPaintIdentityKey is { } previous && previous.Equals(key)) return visualPaintIdentity;
            visualPaintIdentityKey = key;
            return visualPaintIdentity = string.Join(",", new[] {
                        fillColor.R.ToString(CultureInfo.InvariantCulture), fillColor.G.ToString(CultureInfo.InvariantCulture), fillColor.B.ToString(CultureInfo.InvariantCulture), fillColor.A.ToString(CultureInfo.InvariantCulture),
                        strokeColor.R.ToString(CultureInfo.InvariantCulture), strokeColor.G.ToString(CultureInfo.InvariantCulture), strokeColor.B.ToString(CultureInfo.InvariantCulture), strokeColor.A.ToString(CultureInfo.InvariantCulture),
                        fillOpacity?.ToString("R", CultureInfo.InvariantCulture) ?? "null", strokeOpacity?.ToString("R", CultureInfo.InvariantCulture) ?? "null",
                        ((int)blendMode).ToString(CultureInfo.InvariantCulture), hasSoftMask ? "1" : "0", hasUnsupportedEffect ? "1" : "0",
                        UsesStrokeTextPaint(textRenderingMode) ? strokeWidth.ToString("R", CultureInfo.InvariantCulture) : "none",
                        UsesStrokeTextPaint(textRenderingMode) ? strokeLineCap.ToString(CultureInfo.InvariantCulture) : "none",
                        UsesStrokeTextPaint(textRenderingMode) ? strokeLineJoin.ToString(CultureInfo.InvariantCulture) : "none",
                        UsesStrokeTextPaint(textRenderingMode) ? miterLimit.ToString("R", CultureInfo.InvariantCulture) : "none",
                        UsesStrokeTextPaint(textRenderingMode) ? strokeDashIdentity : "none"
                    });
        }
        static int PackColor(OfficeColor color) => (color.R << 24) | (color.G << 16) | (color.B << 8) | color.A;
        static (bool, long) PackOptional(double? value) => (value.HasValue, value.HasValue ? BitConverter.DoubleToInt64Bits(value.Value) : 0L);
        if (fillColorSelection != null) {
            fillColorResolved = fillColorSelection.TryConvert(renderingIntent, out OfficeColor selectedFillColor);
            if (fillColorResolved) {
                fillColor = selectedFillColor;
                fillColorSpace = fillColorSelection.ColorSpace;
            }
        } else if (!initialFillColor.HasValue && outputIntentColorTransform != null &&
            PdfPaintColorSelection.TryCreateDefaultBlack(renderingIntent, outputIntentColorTransform, out fillColorSelection, out OfficeColor defaultFillColor)) {
            fillColor = defaultFillColor;
            fillColorSpace = PdfPageColorSpaceKind.DeviceGray;
        }
        if (strokeColorSelection != null) {
            strokeColorResolved = strokeColorSelection.TryConvert(renderingIntent, out OfficeColor selectedStrokeColor);
            if (strokeColorResolved) {
                strokeColor = selectedStrokeColor;
                strokeColorSpace = strokeColorSelection.ColorSpace;
            }
        } else if (!initialStrokeColor.HasValue && outputIntentColorTransform != null &&
            PdfPaintColorSelection.TryCreateDefaultBlack(renderingIntent, outputIntentColorTransform, out strokeColorSelection, out OfficeColor defaultStrokeColor)) {
            strokeColor = defaultStrokeColor;
            strokeColorSpace = PdfPageColorSpaceKind.DeviceGray;
            strokeColorResolved = true;
        }
        OfficeColor effectiveInitialFillColor = fillColor;
        PdfPageColorSpace effectiveInitialFillColorSpace = fillColorSpace;
        OfficeColor effectiveInitialStrokeColor = strokeColor;
        PdfPageColorSpace effectiveInitialStrokeColorSpace = strokeColorSpace;
        PdfPaintColorSelection? effectiveInitialFillColorSelection = fillColorSelection;
        PdfPaintColorSelection? effectiveInitialStrokeColorSelection = strokeColorSelection;
        var clipPathBuilder = new PdfPageClipPathBuilder(pageHeight);
        List<PdfPageClipPath>? pendingTextClipPaths = null;
        PdfContentOrderKey? pendingTextClipObject = null;
        // Text clips still in force for the scene, innermost last, with the graphics-state depth that set each one.
        List<(int Depth, PdfContentOrderKey TextObject, PdfPageClipPath Frames, PdfContentOrderKey Start)>? openTextClips = null;
        Matrix2D textMatrix = Matrix2D.Identity;
        Matrix2D lineMatrix = Matrix2D.Identity;
        (PdfUnsupportedTextMappingException Failure, int? Stream)? unknownTextPosition = null;
        // One replacement text can cover several parts of a column. Only the first one adds a run, which then reaches to the last.
        (MarkedContentState State, PdfTextSpan Span, double StartX, double StartY)? replacedColumn = null;
        // Paint selects glyphs by code. Reading text and redaction need the text and refuse a code without it.
        const double DefaultCompositeAdvance = 1000D;
        bool drawsUnmappedCodes = !useLogicalTextFilters && !requireMappedText;
        // Graphics state (CTM) and stack
        Matrix2D ctm = Matrix2D.Identity; TextGraphicsStateStack gstack = buffers.GraphicsStates;
        // Operand buffer for the current operator.
        PdfContentOperands args = buffers.Operands;
        PdfContentOperands? numericTextArray = null;
        int pendingLineBreaks = 0;
        bool emittedTextInTextObject = false;
        // Keys are built on demand: most operations never emit a span or open a scope.
        int currentOperatorOffset = 0;
        bool currentContentOrderKeyResolved = false;
        PdfContentOrderKey? currentContentOrderKeyValue = null;
        PdfContentOrderKey? CurrentContentOrderKey() {
            if (!currentContentOrderKeyResolved) {
                currentContentOrderKeyValue = contentOrderPrefix?.Append(currentOperatorOffset + contentOrderOffset);
                currentContentOrderKeyResolved = true;
            }
            return currentContentOrderKeyValue;
        }
        PdfContentOrderKey? currentTextObjectOrderKey = null;
        int textObjectFirstSpanIndex = 0;
        Dictionary<int, (double Along, double Across)>? raisedArabic = null;
        PersistentGraphicsStateFlags textObjectPersistentState = PersistentGraphicsStateFlags.None;
        bool textObjectHasCollateralVisual = false;
        List<PendingPersistentTextState>? pendingPersistentTextStates = null;
        var markedContentStack = new Stack<MarkedContentState>();
        // Only text runs read the stream that holds the current operation, so it is looked up on demand.
        bool currentContentStreamObjectNumberResolved = true;
        int? currentContentStreamObjectNumberValue = contentStreamObjectNumber;
        int? CurrentContentStreamObjectNumber() {
            if (!currentContentStreamObjectNumberResolved) {
                currentContentStreamObjectNumberValue = contentStreamObjectNumberAtOffset?.Invoke(currentOperatorOffset)
                    ?? contentStreamObjectNumber;
                currentContentStreamObjectNumberResolved = true;
            }
            return currentContentStreamObjectNumberValue;
        }
        // Plain string extraction reads most runs through a shorter path with one glyph table per font.
        PlainRunReader? plainRuns = !retainEditingEvidence && useLogicalTextFilters && !requireMappedText && !preserveGlyphText &&
            !ignoreActualText && !initialArtifactContent && inheritedActualTextState is null && onCompletedDrawingScope is null &&
            onTextSpan is null && decodeWithFontWithinLimit is not null && drawingFontForResource is not null
            ? PlainRunReader.Rent(drawingFontForResource, decodeWithFontWithinLimit, sumWidth1000ForFont)
            : null;
        bool markedContentKeepsText = true;
        PdfTextSpan? previousPlainSpan = null;
        var plainBuffer = spans as PdfTextSpan.PlainBuffer;
        PdfContentStreamInterpreter.Interpret(content, maxOperations, operation => {
            cancellationCheck?.Invoke();
            operatorVisitor?.Invoke(operation.Name);
            // The form collector reads this operation's operands before the text visitor consumes them.
            formInvocations?.Visit(operation);
            double paintOrder = GetPaintOrder(operation.OperatorOffset);
            currentOperatorOffset = operation.OperatorOffset;
            currentContentOrderKeyResolved = false;
            currentContentStreamObjectNumberResolved = false;
            string op = operation.Name;
            if (onCompletedDrawingScope != null && !HasActiveHiddenContent() && IsDrawingPaintOperator(op))
                GetActiveDrawingActualTextState()?.ObserveDrawingPaint();
            if (string.Equals(op, "BT", StringComparison.Ordinal)) {
                if (plainRuns is null) currentTextObjectOrderKey = CurrentContentOrderKey();
                textObjectFirstSpanIndex = spans.Count;
                textObjectPersistentState = PersistentGraphicsStateFlags.None;
                textObjectHasCollateralVisual = false;
            } else if (retainEditingEvidence) {
                // Persistent-state tracking only decides which spans can be restamped, an editing concern.
                PersistentGraphicsStateFlags changedState = GetPersistentGraphicsStateFlag(op);
                if (changedState != PersistentGraphicsStateFlags.None) {
                    OverridePendingPersistentState(changedState);
                    if (inText) textObjectPersistentState |= changedState;
                }
                if (string.Equals(op, "Q", StringComparison.Ordinal)) DiscardRestoredPendingState();
                if (IsTextShowOperator(op)) MarkPendingPersistentStateAsUnsafe();
                if (inText && IsNonTextVisualConsumer(op)) textObjectHasCollateralVisual = true;
                else if (!inText && IsNonTextVisualConsumer(op)) MarkPendingPersistentStateAsUnsafe();
            }
            switch (op) {
                case "BT": ApplyPendingTextClippingPath(); inText = true; textMatrix = Matrix2D.Identity; lineMatrix = Matrix2D.Identity; unknownTextPosition = null; pendingLineBreaks = 0; emittedTextInTextObject = false; args.Clear(); break;
                case "ET": ApplyPendingTextClippingPath(); QueueCurrentTextObjectPersistentState(); inText = false; pendingLineBreaks = 0; emittedTextInTextObject = false; args.Clear(); break;
                case "Tf": if (args.Count >= 2) { size = args.NumberOrZero(args.Count - 1); font = ToName(args[args.Count - 2]); args.Clear(); } break;
                case "Tm": if (args.Count >= 6) { SetTextMatrix(args); args.Clear(); } break;
                case "Td": if (args.Count >= 2) { MoveTextLine(args.NumberOrZero(args.Count - 2), args.NumberOrZero(args.Count - 1)); args.Clear(); } break;
                case "TD": if (args.Count >= 2) { double tx = args.NumberOrZero(args.Count - 2); double ty = args.NumberOrZero(args.Count - 1); leading = -ty; MoveTextLine(tx, ty); args.Clear(); } break;
                case "TL": if (args.Count >= 1) { leading = args.NumberOrZero(args.Count - 1); args.Clear(); } break;
                case "T*": MoveToNextTextLine(); args.Clear(); break;
                case "Tc": if (args.Count >= 1) { charSpacing = args.NumberOrZero(args.Count - 1); args.Clear(); } break;
                case "Tw": if (args.Count >= 1) { wordSpacing = args.NumberOrZero(args.Count - 1); args.Clear(); } break;
                case "Tz": if (args.Count >= 1) { hScale = args.NumberOrZero(args.Count - 1) / 100.0; args.Clear(); } break;
                case "Ts": if (args.Count >= 1) { textRise = args.NumberOrZero(args.Count - 1); args.Clear(); } break;
                case "Tr": if (args.Count >= 1) { textRenderingMode = ReadTextRenderingMode(args.NumberOrZero(args.Count - 1)); args.Clear(); } break;
                case "cm": if (args.Count >= 6) { ConcatenateMatrix(); args.Clear(); } break;
                case "w": if (args.Count >= 1) strokeWidth = args.NumberOrZero(args.Count - 1); args.Clear(); break;
                case "J": if (args.Count >= 1) strokeLineCap = (int)args.NumberOrZero(args.Count - 1); args.Clear(); break;
                case "j": if (args.Count >= 1) strokeLineJoin = (int)args.NumberOrZero(args.Count - 1); args.Clear(); break;
                case "M": if (args.Count >= 1) miterLimit = args.NumberOrZero(args.Count - 1); args.Clear(); break;
                case "re": case "m": case "l": case "c": case "v": case "y": case "h": case "n":
                case "f": case "F": case "f*": case "S": case "B": case "B*": case "s": case "b": case "b*":
                    InterpretPathOperator(op);
                    break;
                case "Tj": if (args.Count >= 1) { ShowTextRun(BorrowTextOperand(args.Count - 1), paintOrder, forceCannotRestamp: false); args.Clear(); } break;
                case "TJ": if (args.Count >= 1) { ShowTextArray(args[args.Count - 1], paintOrder); args.Clear(); } break;
                case "q": SaveGraphicsState(); break;
                case "Q": RestoreGraphicsState(); break;
                case "rg": case "RG": case "g": case "G": case "k": case "K": case "sc": case "scn": case "SC": case "SCN":
                    InterpretColorOperator(op);
                    break;
                case "BDC": case "BMC": case "EMC":
                    InterpretMarkedContentOperator(op, operation);
                    markedContentKeepsText = !HasActiveHiddenContent() && !HasActiveArtifact() && GetActiveActualTextState() is null;
                    break;
                default: InterpretStateOperator(op, operation, paintOrder); break;
            }
        }, inlineImageComponentCount: inlineImageComponentCount, maxNestingDepth: maxNestingDepth, maxOperands: maxOperands, inlineImageArrayComponentCount: inlineImageArrayComponentCount, operandBuffer: args, maxGraphicsStateDepth: maxGraphicsStateDepth, isForm: isForm);
        ApplyPendingTextClippingPath();
        CloseTextClips(-1, contentOrderPrefix?.Append(int.MaxValue));
        ReturnGlyphMemos(glyphMemos);
        PlainRunReader.Return(plainRuns);
        ParseBuffers.Return(buffers);
        if (raisedArabic != null) KeepRaisedArabicLettersInTheirWord(spans, firstSpanIndex, raisedArabic);
        return spans;

        // Helpers
        // Graphics-state, color, marked-content and less frequent operators run outside the per-operation callback,
        // so the callback keeps a small stack frame: the runtime clears a method's whole frame on every call.
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        void SaveGraphicsState() {
            gstack.Push(new TextGraphicsState(ctm, font, size, leading, charSpacing, wordSpacing, hScale, textRise, fillColor, fillColorSpace, strokeColor, strokeColorSpace, fillOpacity, strokeOpacity, textRenderingMode, clipPath, blendMode, hasSoftMask, hasUnsupportedEffect, fillColorResolved, renderingIntent, fillColorSelection, strokeColorSelection, strokeWidth, strokeLineCap, strokeLineJoin, miterLimit, strokeDashIdentity, strokeColorResolved));
            args.Clear();
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        void RestoreGraphicsState() {
            if (gstack.Count > 0) {
                ref readonly TextGraphicsState state = ref gstack.Top;
                ctm = state.Ctm;
                font = state.Font;
                size = state.Size;
                leading = state.Leading;
                charSpacing = state.CharSpacing;
                wordSpacing = state.WordSpacing;
                hScale = state.HScale;
                textRise = state.TextRise;
                fillColor = state.FillColor;
                fillColorSpace = state.FillColorSpace;
                strokeColor = state.StrokeColor;
                strokeColorSpace = state.StrokeColorSpace;
                fillOpacity = state.FillOpacity;
                strokeOpacity = state.StrokeOpacity;
                textRenderingMode = state.TextRenderingMode;
                clipPath = state.ClipPath;
                blendMode = state.BlendMode;
                hasSoftMask = state.HasSoftMask;
                hasUnsupportedEffect = state.HasUnsupportedEffect;
                fillColorResolved = state.FillColorResolved;
                strokeColorResolved = state.StrokeColorResolved;
                renderingIntent = state.RenderingIntent;
                fillColorSelection = state.FillColorSelection;
                strokeColorSelection = state.StrokeColorSelection;
                strokeWidth = state.StrokeWidth;
                strokeLineCap = state.StrokeLineCap;
                strokeLineJoin = state.StrokeLineJoin;
                miterLimit = state.MiterLimit;
                strokeDashIdentity = state.StrokeDashIdentity;
                gstack.DiscardTop();
                CloseTextClips(gstack.Count, CurrentContentOrderKey());
            } else {
                ctm = Matrix2D.Identity;
                fillColor = effectiveInitialFillColor;
                fillColorSpace = effectiveInitialFillColorSpace;
                strokeColor = effectiveInitialStrokeColor;
                strokeColorSpace = effectiveInitialStrokeColorSpace;
                fillOpacity = null;
                strokeOpacity = null;
                textRenderingMode = 0;
                clipPath = null;
                blendMode = OfficeBlendMode.Normal;
                hasSoftMask = false;
                hasUnsupportedEffect = initialUnsupportedEffect;
                fillColorResolved = initialFillColorResolved && effectiveInitialFillColorSpace.Kind != PdfPageColorSpaceKind.Pattern;
                strokeColorResolved = initialStrokeColorResolved && effectiveInitialStrokeColorSpace.Kind != PdfPageColorSpaceKind.Pattern;
                renderingIntent = initialRenderingIntent;
                fillColorSelection = effectiveInitialFillColorSelection;
                strokeColorSelection = effectiveInitialStrokeColorSelection;
                strokeWidth = initialStrokeWidth;
                strokeLineCap = initialStrokeLineCap;
                strokeLineJoin = initialStrokeLineJoin;
                miterLimit = initialMiterLimit;
                strokeDashIdentity = initialStrokeDashIdentity;
                CloseTextClips(-1, CurrentContentOrderKey());
            }
            args.Clear();
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        void ConcatenateMatrix() {
            var m2 = new Matrix2D(args.NumberOrZero(args.Count - 6), args.NumberOrZero(args.Count - 5), args.NumberOrZero(args.Count - 4), args.NumberOrZero(args.Count - 3), args.NumberOrZero(args.Count - 2), args.NumberOrZero(args.Count - 1));
            ctm = Matrix2D.Multiply(ctm, m2);
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        void InterpretPathOperator(string op) {
            switch (op) {
                case "re":
                    if (args.Count >= 4) {
                        clipPathBuilder.AddRectanglePath(
                            ctm,
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "m":
                    if (args.Count >= 2) {
                        clipPathBuilder.MoveTo(ctm, args.NumberOrZero(args.Count - 2), args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "l":
                    if (args.Count >= 2) {
                        clipPathBuilder.LineTo(ctm, args.NumberOrZero(args.Count - 2), args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "c":
                    if (args.Count >= 6) {
                        clipPathBuilder.CubicTo(
                            ctm,
                            args.NumberOrZero(args.Count - 6),
                            args.NumberOrZero(args.Count - 5),
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "v":
                    if (args.Count >= 4) {
                        clipPathBuilder.CubicToWithCurrentFirstControl(
                            ctm,
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "y":
                    if (args.Count >= 4) {
                        clipPathBuilder.CubicToWithEndSecondControl(
                            ctm,
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "h":
                    clipPathBuilder.ClosePath();
                    args.Clear();
                    break;
                case "n":
                    clipPathBuilder.Clear();
                    args.Clear();
                    break;
                case "f":
                case "F":
                case "f*":
                case "S":
                case "B":
                case "B*":
                    clipPathBuilder.Clear();
                    args.Clear();
                    break;
                case "s":
                case "b":
                case "b*":
                    clipPathBuilder.ClosePath();
                    clipPathBuilder.Clear();
                    args.Clear();
                    break;
            }
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        void InterpretColorOperator(string op) {
            switch (op) {
                case "rg":
                    if (args.Count >= 3 && TryApplyFillColor(PdfPageColorSpaceKind.DeviceRgb, out OfficeColor rgbFill)) {
                        fillColor = rgbFill;
                        fillColorSpace = PdfPageColorSpaceKind.DeviceRgb;
                        fillColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "RG":
                    if (args.Count >= 3 && TryApplyStrokeColor(PdfPageColorSpaceKind.DeviceRgb, out OfficeColor rgbStroke)) {
                        strokeColor = rgbStroke;
                        strokeColorSpace = PdfPageColorSpaceKind.DeviceRgb;
                        strokeColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "g":
                    if (args.Count >= 1 && TryApplyFillColor(PdfPageColorSpaceKind.DeviceGray, out OfficeColor grayFill)) {
                        fillColor = grayFill;
                        fillColorSpace = PdfPageColorSpaceKind.DeviceGray;
                        fillColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "G":
                    if (args.Count >= 1 && TryApplyStrokeColor(PdfPageColorSpaceKind.DeviceGray, out OfficeColor grayStroke)) {
                        strokeColor = grayStroke;
                        strokeColorSpace = PdfPageColorSpaceKind.DeviceGray;
                        strokeColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "k":
                    if (args.Count >= 4 && TryApplyFillColor(PdfPageColorSpaceKind.DeviceCmyk, out OfficeColor cmykFill)) {
                        fillColor = cmykFill;
                        fillColorSpace = PdfPageColorSpaceKind.DeviceCmyk;
                        fillColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "K":
                    if (args.Count >= 4 && TryApplyStrokeColor(PdfPageColorSpaceKind.DeviceCmyk, out OfficeColor cmykStroke)) {
                        strokeColor = cmykStroke;
                        strokeColorSpace = PdfPageColorSpaceKind.DeviceCmyk;
                        strokeColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "sc":
                case "scn":
                    fillColorResolved = TryApplyFillColor(fillColorSpace, out OfficeColor parsedFillColor);
                    if (fillColorResolved) {
                        fillColor = parsedFillColor;
                    }

                    args.Clear();
                    break;
                case "SC":
                case "SCN":
                    strokeColorResolved = TryApplyStrokeColor(strokeColorSpace, out OfficeColor parsedStrokeColor);
                    if (strokeColorResolved) {
                        strokeColor = parsedStrokeColor;
                    }

                    args.Clear();
                    break;
            }
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        void InterpretMarkedContentOperator(string op, PdfContentOperation operation) {
            switch (op) {
                case "BDC": {
                    var markedState = new MarkedContentState(
                        GetActualText(args.Count > 0 ? args[args.Count - 1] : null),
                        IsArtifactTag(args.Count > 1 ? args[args.Count - 2] : null),
                        operation.HasInvalidOperands ||
                        IsHiddenOptionalContent(args.Count > 1 ? args[args.Count - 2] : null, args.Count > 0 ? args[args.Count - 1] : null),
                        GetMcid(args.Count > 0 ? args[args.Count - 1] : null),
                        IsOptionalContentTag(args.Count > 1 ? args[args.Count - 2] : null),
                        HasLogicalBoundsHint(args.Count > 0 ? args[args.Count - 1] : null),
                        allowExactGlyphMapping: inText && args.Count == 2 && args[0] is string tag && tag == "Span" &&
                            args[1] is PdfContentDictionary { Items.Count: 1 } && GetActiveActualTextState() == null);
                    if (markedState.HasActualText) GetActiveActualTextState()?.RejectLogicalLayoutEvidence();
                    if (onCompletedDrawingScope != null && markedState.HasActualText) {
                        var origin = ctm.Transform(0D, 0D);
                        markedState.BeginDrawingScope(CurrentContentOrderKey(), GetActiveDrawingActualTextState(),
                            markedState.IsHidden || HasActiveHiddenContent() || markedState.IsArtifact ||
                                initialArtifactContent || HasActiveArtifact(), origin.X, pageHeight - origin.Y);
                    }
                    markedContentStack.Push(markedState);
                    args.Clear();
                    break;
                }
                case "BMC":
                    markedContentStack.Push(new MarkedContentState(
                        null,
                        IsArtifactTag(args.Count > 0 ? args[args.Count - 1] : null),
                        operation.HasInvalidOperands));
                    args.Clear();
                    break;
                case "EMC":
                    if (markedContentStack.Count > 0) {
                        MarkedContentState completed = markedContentStack.Pop();
                        completed.CompleteLogicalPaintExtent(spans);
                        completed.CompleteLogicalBaseline(spans);
                        completed.CompleteDrawingScope(CurrentContentOrderKey(), textOutputBudget, onCompletedDrawingScope);
                    }

                    args.Clear();
                    break;
            }
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        void InterpretStateOperator(string op, PdfContentOperation operation, double paintOrder) {
            switch (op) {
                case "d": strokeDashIdentity = BuildStrokeDashIdentity(args); args.Clear(); break;
                case "W":
                case "W*":
                    if (!clipPathBuilder.TryCreateClipPath(op == "W*" ? OfficeFillRule.EvenOdd : OfficeFillRule.NonZero, out PdfPageClipPath parsedClipPath)) {
                        // An empty clipping path removes paint; it does not leave
                        // text unclipped. Keep searchable source spans separately.
                        parsedClipPath = PdfPageClipPath.Rectangle(0D, 0D, 0D, 0D);
                    }
                    clipPath = textClippingBudget.ResolveActiveClip(clipPath, parsedClipPath);

                    args.Clear();
                    break;
                case "gs":
                    if (args.Count >= 1) {
                        ApplyGraphicsStateResource(ToName(args[args.Count - 1]));
                    }

                    args.Clear();
                    break;
                case "cs":
                    fillColorSelection = null;
                    if (args.Count >= 1 && TryReadColorSpace(ToName(args[args.Count - 1]), out PdfPageColorSpace parsedColorSpace)) {
                        fillColorSelection = null;
                        fillColorSpace = parsedColorSpace;
                        fillColorResolved = PdfPaintColorSelection.TryCreateInitial(parsedColorSpace, renderingIntent,
                            outputIntentColorTransform, out fillColorSelection, out OfficeColor initialSpaceFill);
                        if (fillColorResolved) fillColor = initialSpaceFill;
                    } else {
                        fillColorSpace = PdfPageColorSpaceKind.Pattern;
                        fillColorResolved = false;
                    }

                    args.Clear();
                    break;
                case "CS":
                    strokeColorSelection = null;
                    if (args.Count >= 1 && TryReadColorSpace(ToName(args[args.Count - 1]), out PdfPageColorSpace parsedStrokeColorSpace)) {
                        strokeColorSelection = null;
                        strokeColorSpace = parsedStrokeColorSpace;
                        strokeColorResolved = PdfPaintColorSelection.TryCreateInitial(parsedStrokeColorSpace, renderingIntent,
                            outputIntentColorTransform, out strokeColorSelection, out OfficeColor initialSpaceStroke);
                        if (strokeColorResolved) strokeColor = initialSpaceStroke;
                    } else {
                        strokeColorSpace = PdfPageColorSpaceKind.Pattern;
                        strokeColorResolved = false;
                    }

                    args.Clear();
                    break;
                case "ri":
                    if (args.Count == 1 && args[0] is string renderingIntentName) {
                        ApplyRenderingIntent(PdfRenderingIntentResolver.FromName(renderingIntentName));
                    } else {
                        hasUnsupportedEffect = true;
                        MarkPendingPersistentStateAsUnsafe();
                        if (inText) textObjectHasCollateralVisual = true;
                    }
                    args.Clear();
                    break;
                case "BI":
                    args.Clear();
                    break;
                case "'": // move to next line and show text
                    if (args.Count >= 1) { MoveToNextTextLine(); ShowTextRun(BorrowTextOperand(args.Count - 1), paintOrder, forceCannotRestamp: false); }
                    args.Clear();
                    break;
                case "\"": // set spacing and show text
                    if (args.Count >= 3) { wordSpacing = args.NumberOrZero(args.Count - 3); charSpacing = args.NumberOrZero(args.Count - 2); MoveToNextTextLine(); ShowTextRun(BorrowTextOperand(args.Count - 1), paintOrder, forceCannotRestamp: false); }
                    args.Clear();
                    break;
                case "Do":
                    // Share replacement ownership with visible Form paint, retaining its
                    // real glyph geometry when no page-level text anchor emits it first.
                    if (useLogicalTextFilters && args.Count >= 1 && GetActiveActualTextState() is { } formActualText) {
                        formActualText.RejectLogicalLayoutEvidence();
                        onActualTextForm?.Invoke(operation.OperatorOffset, formActualText);
                    } else if (onCompletedDrawingScope != null && args.Count >= 1 &&
                        !HasActiveHiddenContent() && GetActiveDrawingActualTextState() is { } drawingActualText) {
                        onActualTextForm?.Invoke(operation.OperatorOffset, drawingActualText);
                    }
                    args.Clear();
                    break;
                default: args.Clear(); break;
            }
        }

        void QueueCurrentTextObjectPersistentState() {
            if (!retainEditingEvidence) return;
            int spanCount = spans.Count - textObjectFirstSpanIndex;
            if (spanCount <= 0) return;
            if (textObjectHasCollateralVisual) {
                MarkSpansCannotRestamp(textObjectFirstSpanIndex, spanCount);
                return;
            }
            if (textObjectPersistentState != PersistentGraphicsStateFlags.None) {
                (pendingPersistentTextStates ??= new List<PendingPersistentTextState>()).Add(new PendingPersistentTextState(textObjectFirstSpanIndex, spanCount, gstack.Count, textObjectPersistentState));
            }
        }

        void OverridePendingPersistentState(PersistentGraphicsStateFlags changedState) {
            PersistentGraphicsStateFlags overrideable = changedState & ~PersistentGraphicsStateFlags.Transform & ~PersistentGraphicsStateFlags.ExtendedState;
            if (overrideable == PersistentGraphicsStateFlags.None) return;
            if (pendingPersistentTextStates is null) return;
            for (int index = pendingPersistentTextStates.Count - 1; index >= 0; index--) {
                PendingPersistentTextState pending = pendingPersistentTextStates[index];
                pending.Flags &= ~overrideable;
                if (pending.Flags == PersistentGraphicsStateFlags.None) pendingPersistentTextStates.RemoveAt(index);
            }
        }

        void DiscardRestoredPendingState() {
            int restoredDepth = gstack.Count;
            if (pendingPersistentTextStates is null) return;
            for (int index = pendingPersistentTextStates.Count - 1; index >= 0; index--) {
                if (pendingPersistentTextStates[index].GraphicsDepth >= restoredDepth) pendingPersistentTextStates.RemoveAt(index);
            }
        }

        void MarkPendingPersistentStateAsUnsafe() {
            if (pendingPersistentTextStates is null) return;
            for (int index = 0; index < pendingPersistentTextStates.Count; index++) {
                PendingPersistentTextState pending = pendingPersistentTextStates[index];
                MarkSpansCannotRestamp(pending.FirstSpanIndex, pending.SpanCount);
            }
            pendingPersistentTextStates.Clear();
        }

        void MarkSpansCannotRestamp(int firstSpanIndex, int spanCount) {
            if (!retainEditingEvidence) return;
            int end = Math.Min(spans.Count, firstSpanIndex + spanCount);
            for (int index = firstSpanIndex; index < end; index++) {
                if (spans[index].CanRestamp) spans[index] = spans[index].WithCanRestamp(false);
            }
        }

        static PersistentGraphicsStateFlags GetPersistentGraphicsStateFlag(string name) => name switch {
            "g" or "rg" or "k" or "cs" or "sc" or "scn" => PersistentGraphicsStateFlags.FillColor,
            "G" or "RG" or "K" or "CS" or "SC" or "SCN" => PersistentGraphicsStateFlags.StrokeColor,
            "cm" => PersistentGraphicsStateFlags.Transform,
            "w" => PersistentGraphicsStateFlags.LineWidth,
            "J" => PersistentGraphicsStateFlags.LineCap,
            "j" => PersistentGraphicsStateFlags.LineJoin,
            "M" => PersistentGraphicsStateFlags.MiterLimit,
            "d" => PersistentGraphicsStateFlags.Dash,
            "ri" => PersistentGraphicsStateFlags.RenderingIntent,
            "i" => PersistentGraphicsStateFlags.Flatness,
            "gs" => PersistentGraphicsStateFlags.ExtendedState,
            "Tf" => PersistentGraphicsStateFlags.TextFont,
            "Tc" => PersistentGraphicsStateFlags.TextCharacterSpacing,
            "Tw" => PersistentGraphicsStateFlags.TextWordSpacing,
            "Tz" => PersistentGraphicsStateFlags.TextHorizontalScale,
            "TL" or "TD" => PersistentGraphicsStateFlags.TextLeading,
            "Tr" => PersistentGraphicsStateFlags.TextRenderingMode,
            "Ts" => PersistentGraphicsStateFlags.TextRise,
            "\"" => PersistentGraphicsStateFlags.TextCharacterSpacing | PersistentGraphicsStateFlags.TextWordSpacing,
            _ => PersistentGraphicsStateFlags.None
        };

        static bool IsTextShowOperator(string name) => name is "Tj" or "TJ" or "'" or "\"";

        static bool IsNonTextVisualConsumer(string name) => name switch {
            "S" or "s" or "f" or "F" or "f*" or "B" or "B*" or "b" or "b*" or "Do" or "sh" or "BI" => true,
            _ => false
        };

        void SetTextMatrix(PdfContentOperands operands) {
            lineMatrix = new Matrix2D(
                operands.NumberOrZero(operands.Count - 6),
                operands.NumberOrZero(operands.Count - 5),
                operands.NumberOrZero(operands.Count - 4),
                operands.NumberOrZero(operands.Count - 3),
                operands.NumberOrZero(operands.Count - 2),
                operands.NumberOrZero(operands.Count - 1));
            textMatrix = lineMatrix;
            unknownTextPosition = null;
            pendingLineBreaks = 0;
        }

        void MoveTextLine(double tx, double ty) {
            lineMatrix = Matrix2D.Multiply(lineMatrix, Matrix2D.Translation(tx, ty));
            textMatrix = lineMatrix;
            unknownTextPosition = null;
            if (emittedTextInTextObject && Math.Abs(ty) > 0.000001D) {
                pendingLineBreaks++;
            }
        }

        void MoveToNextTextLine() {
            lineMatrix = Matrix2D.Multiply(lineMatrix, Matrix2D.Translation(0, -leading));
            textMatrix = lineMatrix;
            unknownTextPosition = null;
            if (emittedTextInTextObject) {
                pendingLineBreaks++;
            }
        }

        double GetPaintOrder(int operatorIndex) => paintOrderBase + ((operatorIndex + paintOrderOffset) * paintOrderScale);

        bool ShowTextRun(byte[] bytes, double paintOrder, bool forceCannotRestamp, double[]? kerningAfterByte = null,
            bool retryAsOperands = false) {
            if (!inText || bytes == null || bytes.Length == 0) return true;
            if (GetVerticalFont() is { } verticalFont) {
                return useLogicalTextFilters ? ShowVerticalTextColumn(verticalFont, bytes, paintOrder, forceCannotRestamp, kerningAfterByte, retryAsOperands)
                    : ShowVerticalTextRun(verticalFont, bytes, paintOrder);
            }
            if (bytes.Length > 1 && size > 0D && charSpacing > size * SeparatingCharacterSpacingEm && useLogicalTextFilters && mergeKernedTextArrays &&
                !requireMappedText && !preserveGlyphText && kerningAfterByte is null && GetActiveActualTextState() is null && unknownTextPosition is null && ShowsOnlyFigures(bytes)) {
                return ShowSeparatedCodes(bytes, paintOrder);
            }
            return ShowCodes(bytes, paintOrder, forceCannotRestamp, kerningAfterByte, retryAsOperands);
        }

        bool ShowCodes(byte[] bytes, double paintOrder, bool forceCannotRestamp, double[]? kerningAfterByte = null,
            bool retryAsOperands = false) {
            if (plainRuns is not null && unknownTextPosition is null && TryShowPlainRun(plainRuns, bytes, paintOrder, kerningAfterByte)) return true;
            if (onUnmappableText is null || !useLogicalTextFilters || requireMappedText) {
                return ProcessTextRun(bytes, paintOrder, forceCannotRestamp, kerningAfterByte, retryAsOperands: false);
            }
            if (unknownTextPosition is { } unknown) {
                if (AddsTextToClippingPath(textRenderingMode)) throw unknown.Failure;
                onUnmappableText(unknown.Failure, unknown.Stream);
                return true;
            }

            try {
                return ProcessTextRun(bytes, paintOrder, forceCannotRestamp, kerningAfterByte, retryAsOperands);
            } catch (PdfUnsupportedTextMappingException failure) when (!AddsTextToClippingPath(textRenderingMode)) {
                if (retryAsOperands) return false;
                // A missing painted CID has no advance. The independent line matrix
                // remains available to the next explicit text position or line move.
                unknownTextPosition = (failure, CurrentContentStreamObjectNumber());
                onUnmappableText(failure, CurrentContentStreamObjectNumber());
                return true;
            }
        }

        // A spaced-out title is still one word, so only figures are taken apart.
        bool ShowsOnlyFigures(byte[] bytes) {
            int remaining = textOutputBudget.GetRemainingDecodedTextCharacters();
            if (remaining == 0) return false;
            try {
                string text = decodeWithFontWithinLimit != null ? decodeWithFontWithinLimit(font, bytes, remaining) : decodeWithFont(font, bytes);
                int characters = 0;
                for (int index = 0; index < text.Length; index += char.IsSurrogatePair(text, index) ? 2 : 1, characters++) {
                    if (!char.IsDigit(text, index) && !char.IsPunctuation(text, index)) return false;
                }
                return characters > 1;
            } catch (PdfUnsupportedTextMappingException) {
                return false;
            }
        }

        // Character spacing this wide places the figures of separate columns.
        bool ShowSeparatedCodes(byte[] bytes, double paintOrder) {
            PdfFontResource? composite = twoByteFontForResource?.Invoke(font);
            double spacing = charSpacing;
            // The space after a figure is not part of its width.
            charSpacing = 0D;
            try {
                for (int index = 0; index < bytes.Length;) {
                    cancellationCheck?.Invoke();
                    int length = composite is null ? 1 : Math.Max(1, Math.Min(composite.GetCompositeCodeLength(bytes, index), bytes.Length - index));
                    var code = new byte[length];
                    Buffer.BlockCopy(bytes, index, code, 0, length);
                    index += length;
                    Matrix2D codeMatrix = textMatrix;
                    ShowCodes(code, paintOrder, forceCannotRestamp: true);
                    // A code without text paints nothing to read, but the text after it still starts behind its width.
                    double width = unknownTextPosition is null && textMatrix.Equals(codeMatrix)
                        ? GetGlyphWidth1000(code) / 1000D * size + (length == 1 && code[0] == 0x20 ? wordSpacing : 0D) : 0D;
                    textMatrix = Matrix2D.Multiply(textMatrix, Matrix2D.Translation((width + spacing) * hScale, 0D));
                }
            } finally {
                charSpacing = spacing;
            }
            return true;
        }

        PdfFontResource? GetVerticalFont() => twoByteFontForResource?.Invoke(font) is { VerticalMetrics: not null } vertical ? vertical : null;

        // Drawing places the glyphs of a column one by one. Reading text keeps a column as one run that knows where it lies.
        bool ShowVerticalTextColumn(PdfFontResource vertical, byte[] bytes, double paintOrder, bool forceCannotRestamp, double[]? kerningAfterByte,
            bool retryAsOperands) {
            Matrix2D columnMatrix = textMatrix;
            int firstSpan = spans.Count;
            if (!ShowCodes(bytes, paintOrder, forceCannotRestamp, kerningAfterByte, retryAsOperands)) return false;
            if (unknownTextPosition is not null) return true;
            double move = 0D;
            for (int index = 0; index < bytes.Length;) {
                int length = Math.Min(vertical.GetCompositeCodeLength(bytes, index), bytes.Length - index);
                var code = new byte[length];
                Buffer.BlockCopy(bytes, index, code, 0, length);
                index += length;
                move += vertical.VerticalMetrics!.Get(vertical.GetPaintedCid(code), 0D).Advance / 1000D * size + charSpacing +
                    (length == 1 && code[0] == 0x20 ? wordSpacing : 0D) + (kerningAfterByte?[index - 1] ?? 0D);
            }
            textMatrix = Matrix2D.Multiply(columnMatrix, Matrix2D.Translation(0D, move));
            (double endX, double endY) = textMatrix.Transform(0D, 0D);
            (endX, endY) = ctm.Transform(endX, endY);
            MarkedContentState? replacing = GetActiveActualTextState();
            if (spans.Count == firstSpan && replacing is not null && replacedColumn is { } first && ReferenceEquals(first.State, replacing) &&
                PdfVerticalColumn.Create(first.StartX, first.StartY, endX, endY, first.Span.PageFontSize) is { } whole && first.Span.VerticalColumn is { } part &&
                whole.Advance > part.Advance && Math.Abs(PdfAdvancedUnderstandingStages.NormalizeAngle(whole.RotationDegrees - part.RotationDegrees)) <= 0.5D) {
                first.Span.VerticalColumn = whole;
            } else if (spans.Count == firstSpan + 1) {
                (double startX, double startY) = columnMatrix.Transform(0D, 0D);
                (startX, startY) = ctm.Transform(startX, startY);
                if (replacing is not null) replacedColumn = (replacing, spans[firstSpan], startX, startY);
                spans[firstSpan].VerticalColumn = PdfVerticalColumn.Create(startX, startY, endX, endY, spans[firstSpan].PageFontSize);
            }
            return true;
        }

        // Each glyph hangs from its vertical origin, and the text position moves down the column (ISO 32000-1, 9.4.4 and 9.7.4.3).
        bool ShowVerticalTextRun(PdfFontResource vertical, byte[] bytes, double paintOrder) {
            for (int index = 0; index < bytes.Length;) {
                cancellationCheck?.Invoke();
                int length = Math.Min(vertical.GetCompositeCodeLength(bytes, index), bytes.Length - index);
                var code = new byte[length];
                Buffer.BlockCopy(bytes, index, code, 0, length);
                index += length;
                (double advance, double originX, double originY) = vertical.VerticalMetrics!.Get(vertical.GetPaintedCid(code), GetGlyphWidth1000(code));
                Matrix2D columnMatrix = textMatrix;
                textMatrix = Matrix2D.Multiply(columnMatrix, Matrix2D.Translation(-originX / 1000D * size * hScale, -originY / 1000D * size));
                ProcessTextRun(code, paintOrder, forceCannotRestamp: true, kerningAfterByte: null, retryAsOperands: false);
                double spacing = charSpacing + (length == 1 && code[0] == 0x20 ? wordSpacing : 0D);
                textMatrix = Matrix2D.Multiply(columnMatrix, Matrix2D.Translation(0D, advance / 1000D * size + spacing));
            }
            return true;
        }

        // The span and text position the complete path gives a filled run of independently mapped codes.
        bool TryShowPlainRun(PlainRunReader reader, byte[] bytes, double paintOrder, double[]? kerningAfterByte) {
            if (textRenderingMode != 0 || !markedContentKeepsText || !fillColorResolved || fillColorSpace.SuppressesPaint ||
                !reader.TryRead(font, bytes, kerningAfterByte, textOutputBudget.GetRemainingDecodedTextCharacters(), size, charSpacing,
                    wordSpacing, hScale, cancellationCheck, out string text, out double advance)) return false;
            // The order of right-to-left letters needs the glyphs they came from, and a raised one the line it belongs to.
            if ((text.Length > 1 || textRise != 0D) && OfficeTextElements.ContainsRightToLeft(text)) return false;
            textOutputBudget.ChargeDecodedText(reader.Length);
            (double originX, double originY) = textMatrix.Transform(0, textRise);
            (double x, double y) = ctm.Transform(originX, originY);
            (double textEndX, double textEndY) = textMatrix.Transform(advance, textRise);
            (double endX, double endY) = ctm.Transform(textEndX, textEndY);
            (double textUnitX, double textUnitY) = textMatrix.Transform(1D, textRise);
            (double unitX, double unitY) = ctm.Transform(textUnitX, textUnitY);
            double direction = hScale < 0D ? -1D : 1D;
            previousPlainSpan = PdfTextSpan.CreatePlain(plainBuffer, previousPlainSpan, text, font, reader.Font, size,
                ApplyTextOpacity(fillColor, useStrokePaint: false), Matrix2D.Multiply(ctm, textMatrix), x, y,
                Math.Sqrt(((endX - x) * (endX - x)) + ((endY - y) * (endY - y))),
                CalculateRotationDegrees((unitX - x) * direction, (unitY - y) * direction), clipPath, paintOrder, pendingLineBreaks,
                reader.StartsWithSpace, reader.EndsWithSpace, CurrentContentOrderKey(), currentTextObjectOrderKey, GetActiveMcid(),
                reader.GlyphsAreTextElements && endX - x > Math.Max(0.000001D, Math.Abs(endY - y)));
            spans.Add(previousPlainSpan);
            emittedTextInTextObject = true;
            pendingLineBreaks = 0;
            textMatrix = Matrix2D.Multiply(textMatrix, Matrix2D.Translation(advance, 0));
            return true;
        }

        Dictionary<int, GlyphMemo> GetGlyphMemo() {
            if (glyphMemo is null || !ReferenceEquals(glyphMemoFont, font)) {
                glyphMemos ??= new Dictionary<string, Dictionary<int, GlyphMemo>>(StringComparer.Ordinal);
                if (!glyphMemos.TryGetValue(font, out glyphMemo)) {
                    glyphMemo = RentGlyphMemo();
                    glyphMemos.Add(font, glyphMemo);
                }
                glyphMemoFont = font;
            }
            return glyphMemo;
        }
        void RememberGlyphText(byte[] code, string text) {
            Dictionary<int, GlyphMemo> memos = GetGlyphMemo();
            int key = GetGlyphMemoKey(code);
            if (!memos.TryGetValue(key, out GlyphMemo memo) && memos.Count >= MaximumGlyphMemosPerFont) return;
            memo.Text = text;
            memos[key] = memo;
        }
        double MeasureCode(byte[] code) {
            try {
                return sumWidth1000ForFont(font, code);
            } catch (PdfUnsupportedTextMappingException) when (drawsUnmappedCodes) {
                // A code outside the font's codespace selects no CID, so nothing declares its advance.
                return DefaultCompositeAdvance;
            }
        }
        double GetGlyphWidth1000(byte[] code) {
            if (code.Length is not (1 or 2)) return MeasureCode(code);
            Dictionary<int, GlyphMemo> memos = GetGlyphMemo();
            int key = GetGlyphMemoKey(code);
            bool known = memos.TryGetValue(key, out GlyphMemo memo);
            if (memo.HasWidth) return memo.Width;
            double width = MeasureCode(code);
            if (known || memos.Count < MaximumGlyphMemosPerFont) {
                memo.Width = width;
                memo.HasWidth = true;
                memos[key] = memo;
            }
            return width;
        }

        bool ProcessTextRun(byte[] bytes, double paintOrder, bool forceCannotRestamp, double[]? kerningAfterByte,
            bool retryAsOperands) {
            var actualTextState = useLogicalTextFilters && !ignoreActualText ? GetActiveActualTextState() : null;
            bool hasActiveArtifact = initialArtifactContent || HasActiveArtifact();
            bool isArtifact = useLogicalTextFilters && !includeArtifactText && hasActiveArtifact;
            bool isHidden = HasActiveHiddenContent();
            bool recoverRun = onUnmappableText is not null && useLogicalTextFilters && !requireMappedText &&
                !isArtifact && !isHidden && actualTextState is null;
            PdfUnsupportedTextMappingException? unsupportedMapping = null;
            string DecodeRun(byte[] value, int? maximumCharacters = null, bool probe = false) {
                if (unsupportedMapping is not null) return string.Empty;
                int remaining = maximumCharacters ?? textOutputBudget.GetRemainingDecodedTextCharacters();
                if (remaining == 0) {
                    textOutputBudget.ThrowDecodedTextLimitExceeded();
                }
                bool memoize = value.Length is 1 or 2;
                if (memoize && GetGlyphMemo().TryGetValue(GetGlyphMemoKey(value), out GlyphMemo memo) &&
                    memo.Text is string memoText && memoText.Length <= remaining) {
                    return memoText;
                }
                try {
                    string decoded = decodeWithFontWithinLimit != null
                        ? decodeWithFontWithinLimit(font, value, remaining)
                        : decodeWithFont(font, value);
                    if (memoize && decoded != null) RememberGlyphText(value, decoded);
                    return decoded!;
                } catch (PdfUnsupportedTextMappingException) when (drawsUnmappedCodes) {
                    // Paint needs the glyph a code selects, not its text. The empty text keeps the code as an undecoded
                    // glyph; a run with one is then read code by code, so its other glyphs keep their text.
                    if (memoize) RememberGlyphText(value, string.Empty);
                    return string.Empty;
                } catch (PdfUnsupportedTextMappingException error) when (probe || recoverRun ||
                    (useLogicalTextFilters && !requireMappedText && (isArtifact || isHidden || actualTextState is not null))) {
                    // Width probes may supply only a prefix of a composite code. Logical
                    // extraction can also use ActualText or exclude this decoration.
                    if (!probe) unsupportedMapping ??= error;
                    return string.Empty;
                }
            }
            // Declared fixed-width encodings remain two-byte even when their glyphs have no
            // advance or a prefix decodes as ordinary text. Other callers retain the heuristic.
            PdfFontResource? twoByteFont = twoByteFontForResource?.Invoke(font);
            bool twoByte = twoByteFont is not null;
            if (twoByteFont is not null && !twoByteFont.HasCompleteCompositeCodes(bytes, 0, bytes.Length) &&
                onUnmappableText is not null && useLogicalTextFilters && !requireMappedText) {
                // The width provider also serves prefix probes. An actual truncated
                // text operand has an unknown advance even if its prefix is decodable.
                throw new PdfUnsupportedTextMappingException(twoByteFont);
            }
            if (!twoByte && bytes.Length >= 2 && isSimpleFontForResource?.Invoke(font) != true) {
                // Decoders and width providers read probe codes without retaining them.
                byte[] firstCode = reusableSingleByteCode ??= new byte[1];
                firstCode[0] = bytes[0];
                byte[] pairCode = reusableTwoByteCode ??= new byte[2];
                pairCode[0] = bytes[0];
                pairCode[1] = bytes[1];
                string one = DecodeRun(firstCode, probe: true);
                string two = DecodeRun(pairCode, probe: true);
                double firstByteWidth = GetGlyphWidth1000(firstCode);
                firstCode[0] = bytes[1];
                double secondByteWidth = GetGlyphWidth1000(firstCode);
                double pairWidth = GetGlyphWidth1000(pairCode);
                twoByte = (IsNullOrEmptyDecodedGlyph(one) && !IsNullOrEmptyDecodedGlyph(two)) ||
                    (firstByteWidth <= 0 && secondByteWidth <= 0 && pairWidth > 0);
            }
            StringBuilder sbOut = runText.Clear();
            // Most runs decode identically as a whole and glyph by glyph. Only build a second
            // string when the glyph text differs, including when a visual encoding substitutes a glyph.
            string? onlyAppendedText = null;
            int appendedTexts = 0;
            int appendedCharacters = 0;
            bool glyphTextDiffers = false;
            // Per-glyph evidence feeds spans that expose glyphs, paint or visual trimming. Plain
            // logical text reads none of it, so those runs leave the lists empty and reuse code buffers.
            List<double> decodedAdvances = runAdvances;
            List<int> decodedGlyphCharacterLengths = runGlyphCharacterLengths;
            List<byte[]> decodedGlyphBytes = runGlyphBytes;
            List<double> decodedGlyphPaintedAdvances = runGlyphPaintedAdvances;
            List<string> decodedGlyphLogicalTexts = runGlyphLogicalTexts;
            decodedAdvances.Clear();
            decodedGlyphCharacterLengths.Clear();
            decodedGlyphBytes.Clear();
            decodedGlyphPaintedAdvances.Clear();
            decodedGlyphLogicalTexts.Clear();
            bool hasUndecodableGlyph = false;
            double advTotal = 0;
            // A whole fixed-width CID and its glyph use the same memo entry. Resolve both from
            // that entry only when it already holds a complete decode and fits this run's budget.
            Dictionary<int, GlyphMemo>? singleCidMemos = null;
            GlyphMemo singleCidMemo = default;
            int singleCidKey = 0;
            string? decodedFromMemo = null;
            if (bytes.Length == 2 && twoByteFont is { PredefinedCMap: null, Encoding: "Identity-H" or "Identity-V" } &&
                useLogicalTextFilters && retainGlyphAndPaintEvidence && !isArtifact && !isHidden &&
                actualTextState is null && !ignoreActualText && !forceCannotRestamp && kerningAfterByte is null) {
                singleCidMemos = GetGlyphMemo();
                singleCidKey = GetGlyphMemoKey(bytes);
                if (singleCidMemos.TryGetValue(singleCidKey, out singleCidMemo) &&
                    singleCidMemo.HasWidth && singleCidMemo.Text is { } memoText) {
                    int remaining = textOutputBudget.GetRemainingDecodedTextCharacters();
                    if (remaining > 0 && memoText.Length <= remaining) decodedFromMemo = memoText;
                }
            }

            string wholeDecoded = NormalizeDecodedGlyphText(decodedFromMemo ?? DecodeRun(bytes) ?? string.Empty);
            // A complete run is the mapping contract. Later glyph-width decoding can
            // supply fragments of a composite code and must not change that outcome.
            PdfUnsupportedTextMappingException? wholeRunMappingFailure = unsupportedMapping;
            if (retryAsOperands && recoverRun && wholeRunMappingFailure is not null) return false;
            int decodedGlyphCharacters = 0;
            int decodedGlyphCount = 0;
            bool eachDecodedGlyphIsOneTextElement = true;
            // The text of right-to-left letters depends on the order their glyphs are painted in.
            List<string>? rightToLeftGlyphs = wholeDecoded.Length > 1 && OfficeTextElements.ContainsRightToLeft(wholeDecoded)
                ? new List<string>(wholeDecoded.Length) : null;
            bool usedWholeDecodedText = false;
            // Glyphs without any text, each with the number of decoded glyphs before it.
            List<(int Position, byte[] Code)>? undecodedGlyphs = null;
            bool usedVisualEncoding = false;
            // Word spacing moves only single-byte code 32, so a run without one paints its glyphs where they would be
            // without it. Its spans are still drawn and restamped as spaced text.
            bool wordSpacingApplied = false;
            for (int idx = 0; idx < bytes.Length;) {
                cancellationCheck?.Invoke();
                // Predefined CMaps mix one- to four-byte codes; other composite fonts use two bytes.
                int step = twoByteFont is not null
                    ? Math.Min(twoByteFont.GetCompositeCodeLength(bytes, idx), bytes.Length - idx)
                    : twoByte ? (idx + 1 < bytes.Length ? 2 : 1) : 1;
                byte[] g;
                if (step > 2) {
                    g = new byte[step];
                    Buffer.BlockCopy(bytes, idx, g, 0, step);
                } else if (retainGlyphAndPaintEvidence) {
                    g = step == 1 ? SingleByteGlyphCodes[bytes[idx]] : GetSharedGlyphCode(bytes[idx], bytes[idx + 1]);
                } else if (step == 1) {
                    g = reusableSingleByteCode ??= new byte[1];
                    g[0] = bytes[idx];
                } else {
                    g = reusableTwoByteCode ??= new byte[2];
                    g[0] = bytes[idx];
                    g[1] = bytes[idx + 1];
                }
                int remainingGlyphCharacters = textOutputBudget.GetRemainingDecodedTextCharacters() - decodedGlyphCharacters;
                if (remainingGlyphCharacters <= 0) {
                    textOutputBudget.ThrowDecodedTextLimitExceeded();
                }
                // When both results are cached, use one lookup for the glyph's text and width.
                // An oversized mapping still goes through the decoder's limit check.
                GlyphMemo memo = default;
                bool singleGlyphRun = idx == 0 && step == bytes.Length;
                bool hasCompleteMemo = !singleGlyphRun && unsupportedMapping is null && step <= 2 &&
                    GetGlyphMemo().TryGetValue(GetGlyphMemoKey(g), out memo) &&
                    memo is { HasWidth: true, Text: { } memoText } && memoText.Length <= remainingGlyphCharacters;
                string t = singleGlyphRun
                    ? wholeDecoded
                    : NormalizeDecodedGlyphText((hasCompleteMemo ? memo.Text : DecodeRun(g, remainingGlyphCharacters)) ?? string.Empty);
                string logicalGlyphText = t;
                if (!useLogicalTextFilters && visualEncodingForResource != null) {
                    string? encoded = visualEncodingForResource(font, g);
                    if (encoded != null && encoded.Length > 0 && encoded.Length <= remainingGlyphCharacters) {
                        // The visual override names the glyph to paint. Compatibility
                        // normalization belongs to the separate logical text path.
                        t = encoded;
                        usedVisualEncoding = true;
                    }
                }
                if (t.Length > remainingGlyphCharacters) {
                    textOutputBudget.ThrowDecodedTextLimitExceeded();
                }
                decodedGlyphCharacters += t.Length;
                char ch = (t.Length > 0) ? t[0] : '\0';
                if (ch == '\0' && !useLogicalTextFilters) {
                    // Visual projection still paints glyphs whose ToUnicode text is empty or U+0000.
                    t = PdfPaintedGlyphRuns.UndecodedGlyphText;
                    ch = t[0];
                    decodedGlyphCharacters++;
                }
                double w1000 = hasCompleteMemo ? memo.Width
                    : singleGlyphRun && decodedFromMemo is not null ? singleCidMemo.Width
                    : GetGlyphWidth1000(g);
                bool wordSpaced = step == 1 && bytes[idx] == 0x20;
                wordSpacingApplied |= wordSpaced;
                double advGlyph = ((w1000 / 1000.0) * size + charSpacing + (wordSpaced ? wordSpacing : 0)
                    + (kerningAfterByte != null ? kerningAfterByte[idx + step - 1] : 0D)) * hScale;
                if (ch != '\0') {
                    decodedGlyphCount++;
                    rightToLeftGlyphs?.Add(t);
                    eachDecodedGlyphIsOneTextElement &= t.Length == 1 || OfficeTextElements.Count(t) == 1;
                    if (!glyphTextDiffers && (t.Length > wholeDecoded.Length - appendedCharacters ||
                        (t.Length == 1
                            ? wholeDecoded[appendedCharacters] != ch
                            : string.CompareOrdinal(wholeDecoded, appendedCharacters, t, 0, t.Length) != 0))) {
                        sbOut.Append(wholeDecoded, 0, appendedCharacters);
                        glyphTextDiffers = true;
                    }
                    if (glyphTextDiffers) sbOut.Append(t);
                    appendedCharacters += t.Length;
                    onlyAppendedText = appendedTexts++ == 0 ? t : null;
                    if (retainGlyphAndPaintEvidence) {
                        decodedGlyphCharacterLengths.Add(t.Length);
                        decodedGlyphBytes.Add(g);
                        decodedGlyphPaintedAdvances.Add(Math.Abs((w1000 / 1000D) * size * hScale));
                        decodedGlyphLogicalTexts.Add(logicalGlyphText);
                        double perCharacterAdvance = advGlyph / Math.Max(1, t.Length);
                        for (int characterIndex = 0; characterIndex < t.Length; characterIndex++) decodedAdvances.Add(perCharacterAdvance);
                    }
                } else {
                    hasUndecodableGlyph = true;
                    if (retainGlyphAndPaintEvidence) (undecodedGlyphs ??= new()).Add((decodedGlyphBytes.Count, g));
                }
                advTotal += advGlyph;
                idx += step;
            }
            textOutputBudget.ChargeDecodedText(Math.Max(wholeDecoded.Length, decodedGlyphCharacters));
            if (recoverRun && wholeRunMappingFailure is not null) {
                onUnmappableText!(wholeRunMappingFailure, CurrentContentStreamObjectNumber());
                // A failed run still advances text and may participate in clipping.
                ApplyTextClippingPath(advTotal);
                textMatrix = Matrix2D.Multiply(textMatrix, Matrix2D.Translation(advTotal, 0));
                return true;
            }
            bool sameDecodedText = !glyphTextDiffers && appendedCharacters == wholeDecoded.Length;
            string textOut = sameDecodedText ? wholeDecoded : onlyAppendedText ??
                (glyphTextDiffers ? sbOut.ToString() : wholeDecoded.Substring(0, appendedCharacters));
            if (!usedVisualEncoding && ((recoverRun && unsupportedMapping is not null) ||
                (!sameDecodedText && ShouldUseWholeDecodedText(textOut, wholeDecoded)))) {
                textOut = wholeDecoded;
                decodedAdvances.Clear();
                decodedGlyphCharacterLengths.Clear();
                decodedGlyphBytes.Clear();
                decodedGlyphPaintedAdvances.Clear();
                decodedGlyphLogicalTexts.Clear();
                usedWholeDecodedText = true;
            }
            bool replaceInvisibleAnchor = false;
            bool usesVisibleFill = UsesFillTextPaint(textRenderingMode) && !fillColorSpace.SuppressesPaint;
            bool usesVisibleStroke = UsesStrokeTextPaint(textRenderingMode) && !strokeColorSpace.SuppressesPaint;
            bool isVisibleText = usesVisibleFill || usesVisibleStroke;
            if (textOut.Length == 0 && actualTextState is null && !isArtifact && !isHidden) return true;
            string paintedRun = textOut;
            var textOrigin = textMatrix.Transform(0, textRise);
            var (dx, dy) = ctm.Transform(textOrigin.X, textOrigin.Y);
            var textEnd = textMatrix.Transform(advTotal, textRise);
            var (endX, endY) = ctm.Transform(textEnd.X, textEnd.Y);
            double transformedAdvance = Math.Sqrt(((endX - dx) * (endX - dx)) + ((endY - dy) * (endY - dy)));
            var textUnitX = textMatrix.Transform(1D, textRise);
            var textUnitY = textMatrix.Transform(0D, textRise + 1D);
            var (unitXPageX, unitXPageY) = ctm.Transform(textUnitX.X, textUnitX.Y);
            var (unitYPageX, unitYPageY) = ctm.Transform(textUnitY.X, textUnitY.Y);
            double unitXLength = Math.Sqrt(((unitXPageX - dx) * (unitXPageX - dx)) + ((unitXPageY - dy) * (unitXPageY - dy)));
            double unitYLength = Math.Sqrt(((unitYPageX - dx) * (unitYPageX - dx)) + ((unitYPageY - dy) * (unitYPageY - dy)));
            double unitDot = ((unitXPageX - dx) * (unitYPageX - dx)) + ((unitXPageY - dy) * (unitYPageY - dy));
            double unitDeterminant = ((unitXPageX - dx) * (unitYPageY - dy)) - ((unitXPageY - dy) * (unitYPageX - dx));
            double characterAdvanceDirection = hScale < 0D ? -1D : 1D;
            double rotationDegrees = CalculateRotationDegrees(
                (unitXPageX - dx) * characterAdvanceDirection,
                (unitXPageY - dy) * characterAdvanceDirection);
            bool canRestamp = unitXLength > 0.000001D &&
                unitYLength > 0.000001D &&
                unitDeterminant > 0D &&
                Math.Abs(unitXLength - unitYLength) <= Math.Max(unitXLength, unitYLength) * 0.0001D &&
                Math.Abs(unitDot) <= unitXLength * unitYLength * 0.0001D &&
                Math.Abs(hScale - 1D) <= 0.0001D &&
                Math.Abs(charSpacing) <= 0.000001D &&
                Math.Abs(wordSpacing) <= 0.000001D &&
                blendMode == OfficeBlendMode.Normal &&
                !hasSoftMask &&
                !hasUnsupportedEffect &&
                (isVisibleText || textRenderingMode == 3) &&
                fillColorResolved &&
                !HasActiveMcid() &&
                !HasActiveOptionalContent() &&
                !hasActiveArtifact &&
                outputIntentColorTransform == null &&
                !forceCannotRestamp;
            double restampFontSize = size * unitYLength;
            SingleCidSpanEvidence? singleCidEvidence = null;
            if (singleCidMemos is not null && !hasUndecodableGlyph && !usedWholeDecodedText && textOut.Length == 1 &&
                decodedAdvances.Count == 1 && decodedGlyphCharacterLengths.Count == 1 &&
                decodedGlyphPaintedAdvances.Count == 1 && decodedGlyphBytes.Count == 1 &&
                (decodedFromMemo is not null || singleCidMemos.TryGetValue(singleCidKey, out singleCidMemo))) {
                double characterAdvance = decodedAdvances[0] * unitXLength;
                double glyphPaintedAdvance = decodedGlyphPaintedAdvances[0] * unitXLength;
                singleCidEvidence = singleCidMemo.SingleCidEvidence;
                if (singleCidEvidence is null || !singleCidEvidence.HasAdvances(characterAdvance, glyphPaintedAdvance)) {
                    singleCidEvidence = new SingleCidSpanEvidence(decodedGlyphBytes[0], characterAdvance, glyphPaintedAdvance);
                    singleCidMemo.SingleCidEvidence = singleCidEvidence;
                    singleCidMemos[singleCidKey] = singleCidMemo;
                }
            }

            IReadOnlyList<double>? transformedCharacterAdvances =
                retainGlyphAndPaintEvidence && !hasUndecodableGlyph && decodedAdvances.Count == textOut.Length
                    ? singleCidEvidence?.CharacterAdvances ?? ScaleAdvances(decodedAdvances, unitXLength)
                    : null;
            double[]? transformedGlyphPaintedAdvances =
                retainGlyphAndPaintEvidence && decodedGlyphPaintedAdvances.Count == decodedGlyphCharacterLengths.Count
                    ? singleCidEvidence?.GlyphPaintedAdvances ?? ScaleAdvances(decodedGlyphPaintedAdvances, unitXLength)
                    : null;
            bool useStrokePaint = !usesVisibleFill && usesVisibleStroke;
            OfficeColor paintColor = useStrokePaint ? strokeColor : fillColor;
            OfficeColor visibleColor = ApplyTextOpacity(paintColor, useStrokePaint);
            PdfPageClipPath? spanClipPath = clipPath;
            if (onCompletedDrawingScope != null && !isHidden)
                GetActiveDrawingActualTextState()?.ObserveDrawingText(isVisibleText, paintedRun,
                    textRenderingMode == 3 && string.IsNullOrWhiteSpace(paintedRun), dx, pageHeight - dy);
            if (isHidden) {
                // Hidden optional-content still advances text state but should not emit visible/logical spans.
            } else if (isArtifact) {
                // Artifact content is visual decoration, not logical page text.
                if (onArtifactText is not null && isVisibleText && Math.Abs(rotationDegrees) <= 0.5D) onArtifactText(dy, textOut);
            } else if (actualTextState is not null && !actualTextState.ActualTextEmitted) {
                textOut = actualTextState.ReadAndChargeActualText(textOutputBudget);
                actualTextState.ActualTextEmitted = true;
                if (textOut.Length > 0) {
                    AddTextSpan(textOut);
                }
            } else if (actualTextState is not null && isVisibleText && paintedRun.Length > 0 &&
                actualTextState.TryGetInvisibleAnchorText(spans, out string? anchorText)) {
                // A semantic carrier may precede paint. Retain its replacement once,
                // but use the real glyph's visibility and bounds for interaction/OCR.
                replaceInvisibleAnchor = true;
                AddTextSpan(anchorText!);
            } else if (actualTextState is null && textOut.Length > 0) {
                AddTextSpan(textOut);
            }

            bool logicalAnchor = textRenderingMode == 3 && string.IsNullOrWhiteSpace(paintedRun);
            actualTextState?.ObserveLogicalPaint(spans, CurrentContentStreamObjectNumber(), font, size,
                dx, dy, endX, endY, Matrix2D.Multiply(ctm, textMatrix), spanClipPath, pageHeight, paintedRun,
                isHidden || isArtifact || hasUndecodableGlyph || characterAdvanceDirection < 0D ||
                (!logicalAnchor && (!isVisibleText || textRenderingMode != 0 || visibleColor.A <= 3)),
                logicalAnchor, pendingLineBreaks);
            actualTextState?.ObserveLogicalBaselinePaint(spans, CurrentContentStreamObjectNumber(), font, size,
                dx, dy, endX, endY, Matrix2D.Multiply(ctm, textMatrix), spanClipPath, pageHeight, paintedRun,
                hasUndecodableGlyph, isHidden || isArtifact || characterAdvanceDirection < 0D ||
                !isVisibleText || textRenderingMode != 0 || visibleColor.A <= 3,
                logicalAnchor);

            if (!isHidden && !PaintsOnlyBlankGlyphs()) {
                ApplyTextClippingPath(advTotal);
            }

            textMatrix = Matrix2D.Multiply(textMatrix, Matrix2D.Translation(advTotal, 0));
            return true;

            // Blank glyphs have no outline, so they add nothing to the clipping path.
            bool PaintsOnlyBlankGlyphs() {
                if (!AddsTextToClippingPath(textRenderingMode) || hasUndecodableGlyph ||
                    paintedRun.Length == 0 || !string.IsNullOrWhiteSpace(paintedRun)) return false;
                if (isEmptyPaintedGlyphForResource == null) return true;
                for (int index = 0; index < decodedGlyphBytes.Count; index++) {
                    if (isEmptyPaintedGlyphForResource(font, decodedGlyphBytes[index]) == false) return false;
                }
                return true;
            }

            // The run with a space for each blank glyph no map names, and U+FFFD for each other one.
            // Null when nothing in the run has text of its own.
            PdfPartlyMappedText? GetPartlyMappedText() {
                if (decodingEvidenceForResource == null || decodedGlyphBytes.Count == 0 ||
                    decodedGlyphBytes.Count != decodedGlyphCharacterLengths.Count) return null;
                var glyphs = new List<string>(decodedGlyphBytes.Count + 1);
                bool hasMappedText = false;
                int offset = 0, undecoded = 0;
                for (int index = 0; index <= decodedGlyphBytes.Count; index++) {
                    for (; undecodedGlyphs != null && undecoded < undecodedGlyphs.Count && undecodedGlyphs[undecoded].Position == index; undecoded++) {
                        AddUnmapped(undecodedGlyphs[undecoded].Code);
                    }
                    if (index == decodedGlyphBytes.Count) break;
                    byte[] code = decodedGlyphBytes[index];
                    int length = decodedGlyphCharacterLengths[index];
                    if (offset + length > paintedRun.Length) return null;
                    if (decodingEvidenceForResource(font, code).FailureCode is null) {
                        string mapped = paintedRun.Substring(offset, length);
                        hasMappedText |= !string.IsNullOrWhiteSpace(mapped);
                        glyphs.Add(mapped);
                    } else if (length > 0) {
                        AddUnmapped(code);
                    }
                    offset += length;
                }
                if (!hasMappedText) return null;
                // Blank glyphs become spaces first, so only those are trimmed off the edges.
                string text = NormalizeShatteredSpan(string.Concat(glyphs));
                return new PdfPartlyMappedText(text, PaintsRightToLeftGlyphsFromTheLeft() ? GetVisualGlyphLengths(glyphs, text) : null);

                void AddUnmapped(byte[] code) {
                    if (decodingEvidenceForResource(font, code).FailureCode is null) return;
                    bool blank = code.Length == 1 && code[0] == 0x20 || isEmptyPaintedGlyphForResource?.Invoke(font, code) == true;
                    glyphs.Add(blank ? " " : "\uFFFD");
                }
            }

            bool PaintsRightToLeftGlyphsFromTheLeft() => rightToLeftGlyphs is not null && actualTextState is null &&
                !usedWholeDecodedText && advTotal > 0D && unitDeterminant > 0D;

            void AddTextSpan(string rawText) {
                bool logicalLeadingSpace = char.IsWhiteSpace(rawText[0]);
                bool logicalTrailingSpace = char.IsWhiteSpace(rawText[rawText.Length - 1]);
                string normalizedText = NormalizeShatteredSpan(rawText);
                if (normalizedText.Length == 0) {
                    return;
                }
                if (!replaceInvisibleAnchor) onTextSpan?.Invoke(normalizedText.Length);
                string paintedText = paintedRun;
                bool visibleGlyphsMatchLogicalText = ReferenceEquals(paintedText, rawText) || string.Equals(
                    NormalizeShatteredSpan(paintedText),
                    normalizedText,
                    StringComparison.Ordinal);
                // Visual projection draws the painted glyphs: interior whitespace runs stay as painted,
                // while logical text collapses them. Only edge whitespace is removed from the visual run.
                string spanText = preserveGlyphText && actualTextState is null ? paintedText : normalizedText;
                int visualTrimmedLeadingChars = 0;
                if (!useLogicalTextFilters && actualTextState is null) {
                    string paintedVisual = TrimUnpaintedEdgeWhitespace(paintedText, decodedGlyphCharacterLengths,
                        decodedGlyphBytes, font, isEmptyPaintedGlyphForResource, out visualTrimmedLeadingChars);
                    if (paintedVisual.Length > 0 &&
                        string.Equals(NormalizeShatteredSpan(paintedVisual), normalizedText, StringComparison.Ordinal)) {
                        spanText = paintedVisual;
                    }
                }
                double spanX = dx;
                double spanY = dy;
                double spanEndX = endX;
                double spanEndY = endY;
                double spanAdvance = transformedAdvance;
                Matrix2D spanTextMatrix = textMatrix;
                IReadOnlyList<double>? spanCharacterAdvances = string.Equals(spanText, paintedText, StringComparison.Ordinal)
                    ? transformedCharacterAdvances
                    : GetTrailingTrimmedAdvances(paintedText, spanText, transformedCharacterAdvances) ??
                        (actualTextState is null ? PdfTextAdvanceProjection.GetCollapsedAdvances(paintedText, spanText, transformedCharacterAdvances) : null);
                List<int> spanGlyphCharacterLengths = decodedGlyphCharacterLengths;
                List<byte[]> spanGlyphBytes = decodedGlyphBytes;
                List<string> spanLogicalGlyphTexts = decodedGlyphLogicalTexts;
                double[]? spanGlyphPaintedAdvances = transformedGlyphPaintedAdvances;
                int spanGlyphCount = decodedGlyphCount;
                // Visual projection paints the trimmed text, so its origin, advance and glyph arrays must
                // describe only those glyphs. Otherwise a run such as "e " stretches "e" over the space.
                // Logical spans keep edge whitespace because editing and redaction match the complete run.
                if (!useLogicalTextFilters && actualTextState is null && !hasUndecodableGlyph &&
                    transformedCharacterAdvances != null && decodedAdvances.Count == paintedText.Length &&
                    TryGetPaintedEdgeWhitespace(paintedText, spanText, decodedGlyphCharacterLengths,
                        visualTrimmedLeadingChars, out int leadingGlyphs, out int keptGlyphs)) {
                    int leadingCharacters = visualTrimmedLeadingChars;
                    double leadingAdvance = 0D;
                    for (int index = 0; index < leadingCharacters; index++) leadingAdvance += decodedAdvances[index];
                    double keptAdvance = 0D;
                    for (int index = leadingCharacters; index < leadingCharacters + spanText.Length; index++) keptAdvance += decodedAdvances[index];
                    var keptStart = textMatrix.Transform(leadingAdvance, textRise);
                    (spanX, spanY) = ctm.Transform(keptStart.X, keptStart.Y);
                    var keptEnd = textMatrix.Transform(leadingAdvance + keptAdvance, textRise);
                    (spanEndX, spanEndY) = ctm.Transform(keptEnd.X, keptEnd.Y);
                    spanAdvance = Math.Sqrt(((spanEndX - spanX) * (spanEndX - spanX)) + ((spanEndY - spanY) * (spanEndY - spanY)));
                    spanTextMatrix = Matrix2D.Multiply(textMatrix, Matrix2D.Translation(leadingAdvance, 0));
                    spanCharacterAdvances = transformedCharacterAdvances.Skip(leadingCharacters).Take(spanText.Length).ToArray();
                    spanGlyphCharacterLengths = decodedGlyphCharacterLengths.GetRange(leadingGlyphs, keptGlyphs);
                    spanGlyphBytes = decodedGlyphBytes.Count == decodedGlyphCharacterLengths.Count
                        ? decodedGlyphBytes.GetRange(leadingGlyphs, keptGlyphs)
                        : decodedGlyphBytes;
                    spanLogicalGlyphTexts = decodedGlyphLogicalTexts.Count == decodedGlyphCharacterLengths.Count
                        ? decodedGlyphLogicalTexts.GetRange(leadingGlyphs, keptGlyphs)
                        : decodedGlyphLogicalTexts;
                    spanGlyphPaintedAdvances = transformedGlyphPaintedAdvances?.Length == decodedGlyphCharacterLengths.Count
                        ? transformedGlyphPaintedAdvances.Skip(leadingGlyphs).Take(keptGlyphs).ToArray()
                        : transformedGlyphPaintedAdvances;
                    spanGlyphCount = keptGlyphs;
                    paintedText = spanText;
                }

                int spanGlyphCharacters = 0;
                for (int index = 0; index < spanGlyphCharacterLengths.Count; index++) spanGlyphCharacters += spanGlyphCharacterLengths[index];
                bool spanGlyphsCoverPaintedText = retainGlyphAndPaintEvidence && !hasUndecodableGlyph && spanGlyphCharacters == paintedText.Length;
                var span = new PdfTextSpan(
                    spanText,
                    font,
                    size,
                    spanX,
                    spanY,
                    spanAdvance,
                    visibleColor,
                    isVisibleText,
                    rotationDegrees,
                    baseFontForResource?.Invoke(font),
                    spanClipPath,
                    paintOrder,
                    drawingFontForResource is null ? drawingFontFamilyForResource?.Invoke(font) : null,
                    pendingLineBreaks,
                    logicalLeadingSpace,
                    logicalTrailingSpace,
                    CurrentContentOrderKey(),
                    spanCharacterAdvances,
                    textRenderingMode,
                    canRestamp && visibleGlyphsMatchLogicalText && !hasUndecodableGlyph,
                    restampFontSize,
                    paintedText,
                    Math.Abs(charSpacing) <= 0.000001D && Math.Abs(wordSpacing) <= 0.000001D,
                    // A hyphen that divides a word belongs to the content of that word.
                    GetActiveMcid() ?? (actualTextState is { IsSoftHyphen: true } && spans.Count > 0 && spans[spans.Count - 1].ContentStreamObjectNumber == CurrentContentStreamObjectNumber()
                        ? spans[spans.Count - 1].MarkedContentId : null),
                    CurrentContentStreamObjectNumber(),
                    currentTextObjectOrderKey,
                    Matrix2D.Multiply(ctm, spanTextMatrix),
                    retainGlyphAndPaintEvidence ? GetVisualPaintIdentity() : null,
                    spanGlyphsCoverPaintedText ? spanGlyphCharacterLengths : null,
                    spanGlyphsCoverPaintedText && spanGlyphBytes.Count == spanGlyphCharacterLengths.Count
                        ? (IReadOnlyList<byte[]>?)singleCidEvidence?.GlyphCodes ?? spanGlyphBytes
                        : null,
                    spanGlyphPaintedAdvances?.Length == spanGlyphCharacterLengths.Count &&
                        !hasUndecodableGlyph && spanGlyphCharacters == paintedText.Length
                        ? spanGlyphPaintedAdvances
                        : null,
                    characterAdvanceDirection,
                    actualTextState is not null,
                    isType3FontResource?.Invoke(font) == true,
                    glyphSequenceProgressesLeftToRight: actualTextState is null &&
                        !usedWholeDecodedText &&
                        spanGlyphCount >= 2 &&
                        eachDecodedGlyphIsOneTextElement &&
                        spanGlyphCount == OfficeTextElements.Count(spanText) &&
                        spanEndX - spanX > Math.Max(0.000001D, Math.Abs(spanEndY - spanY)),
                    isArtifactContent: hasActiveArtifact,
                    fontWeight: fontWeightForResource?.Invoke(font),
                    fontDescriptorFlags: fontDescriptorFlagsForResource?.Invoke(font),
                    embeddedLineBreakCounts: GetEmbeddedLineBreakCounts(rawText, normalizedText.Length),
                    adoptEvidenceArrays: true,
                    drawingFontSource: drawingFontForResource?.Invoke(font));
                span.HorizontalScale = hScale;
                if (PaintsRightToLeftGlyphsFromTheLeft()) span.VisualGlyphLengths = GetVisualGlyphLengths(rightToLeftGlyphs!, spanText);
                if (!wordSpacingApplied && Math.Abs(wordSpacing) > 0.000001D && Math.Abs(charSpacing) <= 0.000001D) {
                    span.MarkUnusedWordSpacing();
                }
                if (actualTextState is null && spanCharacterAdvances is null && transformedCharacterAdvances != null) {
                    span.LeadingTrimmedCharacterBoundaries = PdfTextAdvanceProjection.GetCollapsedBoundaries(
                        paintedText, spanText, transformedCharacterAdvances, characterAdvanceDirection);
                }
                if (useLogicalTextFilters && (!span.CanScaleAggregateAdvance || kerningAfterByte != null)
                    && spanGlyphsCoverPaintedText && spanGlyphPaintedAdvances != null && transformedCharacterAdvances != null) {
                    span.SpacedPaintedGlyphCenters = new PdfSpacedGlyphCenters(
                        paintedText, spanText, transformedCharacterAdvances, span.GlyphCharacterLengths!,
                        spanGlyphPaintedAdvances, characterAdvanceDirection, actualTextState != null);
                }
                PdfTextDecodingEvidence decodingEvidence = wholeRunMappingFailure is not null
                    ? new PdfTextDecodingEvidence(PdfTextDecodingSource.Unmappable,
                        wholeRunMappingFailure.EncodingName, wholeRunMappingFailure.HasDeclaredToUnicode)
                    : decodingEvidenceForResource?.Invoke(font, bytes) ?? PdfTextDecodingEvidence.Unknown;
                span.SetDecodingEvidence(actualTextState is not null ? decodingEvidence.WithActualText() : decodingEvidence);
                if (actualTextState is null && !usedWholeDecodedText && decodingEvidence.UnmappedCodeBytes > 0 &&
                    wholeRunMappingFailure is null) span.PartlyMappedText = GetPartlyMappedText();
                if (actualTextState is not null) span.SetSourceActualText(rawText);
                else if (ignoreActualText && GetActiveActualTextState() is { ActualTextEmitted: false } unread) {
                    span.SetSourceActualText(unread.ReadAndChargeActualText(textOutputBudget));
                    unread.ActualTextEmitted = true;
                }
                if (usesVisibleFill && !fillColorResolved || usesVisibleStroke &&
                    (!strokeColorResolved || !IsSolidTextDash(strokeDashIdentity))) {
                    span.MarkUnresolvedPaint();
                }
                if (usesVisibleStroke && ApplyTextOpacity(strokeColor, true).A > 3) {
                    // Text strokes use the user-space line width of the CTM, not the text matrix.
                    double strokeScale = Math.Sqrt(Math.Abs((ctm.A * ctm.D) - (ctm.B * ctm.C)));
                    var dashKey = (strokeDashIdentity, strokeScale);
                    outlineDashCache ??= new Dictionary<(string Identity, double Scale), (IReadOnlyList<double>? Pattern, double Phase)>();
                    if (outlineDashCache.TryGetValue(dashKey, out var dash) ||
                        TryReadOutlineDash(strokeDashIdentity, strokeScale, out dash.Pattern, out dash.Phase)) {
                        if (outlineDashCache.Count < 64) outlineDashCache[dashKey] = dash;
                        span.SetOutlineStroke(ApplyTextOpacity(strokeColor, true), Math.Abs(strokeWidth) * strokeScale,
                            dash.Pattern, dash.Phase,
                            strokeLineCap == 1 ? OfficeStrokeLineCap.Round : strokeLineCap == 2 ? OfficeStrokeLineCap.Square : OfficeStrokeLineCap.Butt,
                            strokeLineJoin == 1 ? OfficeStrokeLineJoin.Round : strokeLineJoin == 2 ? OfficeStrokeLineJoin.Bevel : OfficeStrokeLineJoin.Miter,
                            miterLimit);
                    }
                    double scaleEnvelope = Math.Max(Math.Abs(ctm.A) + Math.Abs(ctm.C), Math.Abs(ctm.B) + Math.Abs(ctm.D));
                    double joinEnvelope = strokeLineJoin == 0 ? Math.Max(1D, miterLimit) : 1D;
                    span.SetVisibleStrokePadding(Math.Max(0.5D, Math.Abs(strokeWidth)) * scaleEnvelope * joinEnvelope / 2D);
                }
                if (usesVisibleFill && usesVisibleStroke && ApplyTextOpacity(strokeColor, true).A > 3) {
                    span.MarkAdditionalVisiblePaint();
                }
                if (usedVisualEncoding && actualTextState is null) {
                    string logicalText = NormalizeShatteredSpan(wholeDecoded);
                    if (logicalText.Length > 0 && !string.Equals(logicalText, span.Text, StringComparison.Ordinal)) {
                        span.SetLogicalDrawingText(logicalText);
                        if (spanLogicalGlyphTexts.Count == spanGlyphCharacterLengths.Count &&
                            string.Equals(string.Concat(spanLogicalGlyphTexts), logicalText, StringComparison.Ordinal))
                            span.SetLogicalGlyphTexts(spanLogicalGlyphTexts.ToArray());
                    }
                }
                int spanIndex = spans.Count;
                if (replaceInvisibleAnchor) {
                    spanIndex = actualTextState!.ReplaceInvisibleAnchor(spans, span);
                    raisedArabic?.Remove(spanIndex);
                }
                if (textRise != 0D && unitXLength > 0D && spanText.Any(PdfArabicPaintedForms.IsArabicLetterOrForm)) {
                    double riseScale = textRise * characterAdvanceDirection / unitXLength;
                    (raisedArabic ??= new Dictionary<int, (double Along, double Across)>()).Add(spanIndex, (unitDot * riseScale, unitDeterminant * riseScale));
                }
                if (!replaceInvisibleAnchor) {
                    spans.Add(span);
                    actualTextState?.RememberLogicalLayoutSpan(spans, spans.Count - 1);
                    if (actualTextState is not null && textRenderingMode == 3 && string.IsNullOrWhiteSpace(paintedText))
                        actualTextState.RememberInvisibleAnchor(spans, spans.Count - 1);
                }
                emittedTextInTextObject = true;
                pendingLineBreaks = 0;
            }
        }

        void ApplyTextClippingPath(double advance) {
            // Type 3 glyphs ignore the text rendering mode and never clip.
            if (!AddsTextToClippingPath(textRenderingMode) || size <= 0D || Math.Abs(advance) <= 0.000001D ||
                isType3FontResource?.Invoke(font) == true) {
                return;
            }

            double left = advance < 0D ? advance : 0D;
            double width = Math.Abs(advance);
            double descent = Math.Max(0.001D, size * 0.25D);
            double height = Math.Max(0.001D, size + descent);
            Matrix2D textToPage = Matrix2D.Multiply(ctm, textMatrix);
            if (PdfPageClipPathBuilder.TryCreateTransformedRectangle(
                    textToPage,
                    left,
                    textRise - descent,
                    width,
                    height,
                    pageHeight,
                    OfficeFillRule.NonZero,
                    out PdfPageClipPath textClipPath)) {
                textClippingBudget.ChargePath();
                (pendingTextClipPaths ??= new List<PdfPageClipPath>()).Add(textClipPath);
                pendingTextClipObject = currentTextObjectOrderKey;
            }
        }

        void ApplyPendingTextClippingPath() {
            if (pendingTextClipPaths is null) return;
            if (PdfPageClipPath.TryCombineTextClippingPaths(pendingTextClipPaths, out PdfPageClipPath textClipPath)) {
                if (onCompletedDrawingScope != null && pendingTextClipObject != null && CurrentContentOrderKey() is { } start) {
                    (openTextClips ??= new()).Add((gstack.Count, pendingTextClipObject, textClipPath, start));
                } else {
                    clipPath = textClippingBudget.ResolveActiveClip(clipPath, textClipPath);
                }
            }
            pendingTextClipPaths.Clear();
        }

        // A restore drops the clips set since the matching save.
        void CloseTextClips(int depth, PdfContentOrderKey? end) {
            if (openTextClips == null || end == null) return;
            for (int index = openTextClips.Count - 1; index >= 0 && openTextClips[index].Depth > depth; index--) {
                var clip = openTextClips[index];
                openTextClips.RemoveAt(index);
                onCompletedDrawingScope!(new DrawingTextClipScope(clip.TextObject, clip.Frames, clip.Start, end));
            }
        }

        MarkedContentState? GetActiveActualTextState() {
            if (inheritedActualTextState != null) return inheritedActualTextState;
            foreach (var state in markedContentStack) {
                if (state.HasActualText) {
                    return state;
                }
            }

            return null;
        }

        MarkedContentState? GetActiveDrawingActualTextState() {
            foreach (MarkedContentState state in markedContentStack) if (state.HasActualText) return state;
            return inheritedActualTextState;
        }

        bool HasActiveArtifact() {
            // InDesign marks the hyphens it adds at line ends as artifacts. Without them the halves of a word look like two words.
            if (markedContentStack.Count > 1 && !ignoreActualText && GetActiveActualTextState() is { IsSoftHyphen: true }) return false;
            foreach (var state in markedContentStack) {
                if (state.IsArtifact) {
                    return true;
                }
            }

            return false;
        }

        bool HasActiveHiddenContent() {
            foreach (var state in markedContentStack) {
                if (state.IsHidden) {
                    return true;
                }
            }

            return false;
        }

        bool HasActiveMcid() {
            foreach (var state in markedContentStack) if (state.HasMcid) return true;
            return false;
        }

        bool HasActiveOptionalContent() {
            foreach (var state in markedContentStack) if (state.IsOptionalContent) return true;
            return false;
        }

        int? GetActiveMcid() {
            foreach (var state in markedContentStack) if (state.Mcid.HasValue) return state.Mcid;
            return null;
        }

        int? GetMcid(object? propertyObject) {
            if (propertyObject is string propertyName) return mcidForProperty?.Invoke(propertyName);
            if (propertyObject is not PdfContentDictionary dictionary || !dictionary.Items.TryGetValue("MCID", out object? value)) return null;
            return TryGetMcid(value);
        }

        static bool IsOptionalContentTag(object? tag) =>
            tag is string name && string.Equals(name, "OC", StringComparison.Ordinal);

        ActualTextValue? GetActualText(object? propertyObject) {
            if (propertyObject is string propertyName) {
                byte[]? propertyBytes = actualTextForProperty?.Invoke(propertyName);
                return propertyBytes is null ? (ActualTextValue?)null : new ActualTextValue(propertyBytes);
            }

            if (propertyObject is PdfContentDictionary dictionary &&
                dictionary.Items.TryGetValue("ActualText", out var value) &&
                value is byte[] bytes) {
                return new ActualTextValue(bytes);
            }

            return null;
        }

        static bool IsArtifactTag(object? tag) =>
            tag is string name && string.Equals(name, "Artifact", StringComparison.Ordinal);

        bool IsHiddenOptionalContent(object? tag, object? property) =>
            tag is string tagName &&
            string.Equals(tagName, "OC", StringComparison.Ordinal) &&
            ((property is string propertyName &&
                optionalContentVisibility?.IsHidden(propertyName) == true) ||
             (property is PdfContentDictionary dictionary &&
                dictionary.OptionalContentReferences != null &&
                optionalContentVisibility?.IsHidden(dictionary.OptionalContentReferences) == true));

        void ShowTextArray(object arrObj, double paintOrder) {
            if (!inText || arrObj == null) return;
            // The tokenizer lends mixed TJ arrays as typed operands; numeric arrays arrive as double[].
            PdfContentOperands? list = arrObj as PdfContentOperands;
            if (list == null) {
                if (arrObj is double[] numericItems) {
                    list = numericTextArray ??= new PdfContentOperands();
                    list.Clear();
                    foreach (double item in numericItems) list.AddNumber(item);
                } else if (arrObj is List<object> items) {
                    list = numericTextArray ??= new PdfContentOperands();
                    list.Clear();
                    list.AddRange(items);
                }
            }
            if (list == null) return;
            bool hasPositioningAdjustment = false;
            for (int index = 0; index < list.Count && !hasPositioningAdjustment; index++) {
                hasPositioningAdjustment = list.TryGetNumber(index, out double value) && Math.Abs(value) > 0.000001D;
            }
            // Glyph-exact reads (redaction and editing evidence) keep one run per encoded string.
            if (hasPositioningAdjustment && mergeKernedTextArrays && useLogicalTextFilters && adjustKerningFromTJ &&
                !requireMappedText && !preserveGlyphText && (TryShowWordsBetweenSpacedLetters(list, paintOrder) || TryShowKernedTextArray(list, paintOrder))) return;
            for (int j = 0; j < list.Count; j++) {
                if (list.IsString(j)) { ShowTextRun((byte[])list[j], paintOrder, hasPositioningAdjustment); }
                else if (adjustKerningFromTJ && list.TryGetNumber(j, out double num)) {
                    MoveByTextArrayAdjustment(num);
                }
            }
        }

        // Some producers justify a line with character spacing as wide as a space and take it back between the letters
        // of a word: "(t)234(o)0(b)234(e)" with a spacing of 0.234 em reads "to be". What is left of the spacing is the
        // space. Letter-spaced text takes nothing back, and text with space characters marks its own words, unless the
        // spacing is wide enough to set columns: then the space characters part the words and the spacing the cells.
        bool TryShowWordsBetweenSpacedLetters(PdfContentOperands list, double paintOrder) {
            const double SpaceToGlyphWidth = 0.25D;
            // Text that clips adds one path for each run, so its words stay together.
            if (AddsTextToClippingPath(textRenderingMode)) return false;
            if (!(charSpacing > 0D) || size <= 0D || unknownTextPosition is not null || GetActiveActualTextState() is not null || GetVerticalFont() is not null) return false;
            bool setsColumns = charSpacing > size * SeparatingCharacterSpacingEm;
            int takenBack = 0, totalBytes = 0;
            for (int index = 0; index < list.Count; index++) {
                if (list.IsString(index)) totalBytes = checked(totalBytes + list.StringLength(index));
                else if (!list.TryGetNumber(index, out double number)) return false;
                else if (Math.Abs(charSpacing - number / 1000D * size) <= charSpacing * 0.25D) takenBack++;
            }
            if (takenBack < 2) return false;

            PdfFontResource? composite = twoByteFontForResource?.Invoke(font);
            var bytes = new byte[totalBytes];
            var codeEnds = new List<int>();
            var gaps = new List<double>();
            int offset = 0;
            double leading = 0D, width = 0D;
            for (int index = 0; index < list.Count; index++) {
                if (list.TryGetNumber(index, out double number)) {
                    double move = -number / 1000D * size;
                    if (gaps.Count == 0) leading += move;
                    else gaps[gaps.Count - 1] += move;
                    continue;
                }
                int end = offset + list.StringLength(index);
                list.CopyStringTo(index, bytes, offset);
                while (offset < end) {
                    cancellationCheck?.Invoke();
                    int length = composite is null ? 1 : Math.Max(1, composite.GetCompositeCodeLength(bytes, offset));
                    bool isSpace = length == 1 && bytes[offset] == 0x20;
                    if (offset + length > end || isSpace && !setsColumns) return false;
                    var code = new byte[length];
                    Buffer.BlockCopy(bytes, offset, code, 0, length);
                    try {
                        width += GetGlyphWidth1000(code) / 1000D * size;
                    } catch (PdfUnsupportedTextMappingException) {
                        // Showing the array as it is written reports or skips the code.
                        return false;
                    }
                    offset += length;
                    codeEnds.Add(offset);
                    gaps.Add(charSpacing + (isSpace ? wordSpacing : 0D));
                }
            }
            int positions = codeEnds.Count - 1;
            double space = codeEnds.Count == 0 ? 0D : width / codeEnds.Count * SpaceToGlyphWidth;
            if (positions < 2 || charSpacing < space) return false;
            takenBack = 0;
            for (int index = 0; index < positions; index++) {
                if (gaps[index] < -charSpacing) return false;
                if (Math.Abs(gaps[index]) <= charSpacing * 0.25D) takenBack++;
            }
            if (takenBack < 2 || takenBack * 3 < positions || !ReadsAsSpacedWords(bytes, codeEnds.Count, setsColumns)) return false;

            (double spacing, double wordSpace) = (charSpacing, wordSpacing);
            charSpacing = wordSpacing = 0D;
            try {
                textMatrix = Matrix2D.Multiply(textMatrix, Matrix2D.Translation(leading * hScale, 0D));
                int firstCode = 0;
                for (int index = 0; index <= positions; index++) {
                    if (index < positions && gaps[index] < Math.Max(space, spacing * 0.25D)) continue;
                    int start = firstCode == 0 ? 0 : codeEnds[firstCode - 1];
                    var word = new byte[codeEnds[index] - start];
                    Buffer.BlockCopy(bytes, start, word, 0, word.Length);
                    var kerning = new double[word.Length];
                    for (int code = firstCode; code < index; code++) kerning[codeEnds[code] - start - 1] = gaps[code];
                    ShowCodes(word, paintOrder, forceCannotRestamp: true, kerning);
                    textMatrix = Matrix2D.Multiply(textMatrix, Matrix2D.Translation(gaps[index] * hScale, 0D));
                    firstCode = index + 1;
                }
            } finally {
                (charSpacing, wordSpacing) = (spacing, wordSpace);
            }
            return true;
        }

        // Figures and dot leaders are spaced to fill a column. Chinese and Japanese have no spaces to find, and the letters
        // of right-to-left words are placed one by one.
        bool ReadsAsSpacedWords(byte[] bytes, int codes, bool withSpaces) {
            int remaining = textOutputBudget.GetRemainingDecodedTextCharacters();
            if (remaining == 0) return false;
            try {
                string text = decodeWithFontWithinLimit != null ? decodeWithFontWithinLimit(font, bytes, remaining) : decodeWithFont(font, bytes);
                // A code mapped to nothing would take no room as a word of its own.
                if (text.Length < codes) return false;
                int letters = 0;
                foreach (char character in text) {
                    if (character != ' ' && char.IsWhiteSpace(character) || character == ' ' && !withSpaces || PdfWriter.IsEastAsianText(character)) return false;
                    if (char.IsLetter(character)) letters++;
                }
                return letters * 2 >= text.Length && !OfficeTextElements.ContainsRightToLeft(text);
            } catch (PdfUnsupportedTextMappingException) {
                return false;
            }
        }

        // Producers kern with small TJ adjustments between the strings of one array. Logical
        // extraction keeps such an array as one run, folding each adjustment into the advance
        // of the glyph before it, so words are not split at kerning pairs. Larger moves
        // (tab-like gaps) keep each string positioned separately.
        bool TryShowKernedTextArray(PdfContentOperands list, double paintOrder) {
            const double MaximumKerning1000 = 300D;
            // Producers such as pdfTeX encode word gaps as TJ moves without space glyphs.
            // Only tightening or a loosening well below a word space can join strings.
            const double MaximumLoosening1000 = 120D;
            // Restamping drops pair kerning. Kerning mostly tightens pairs; wider moves and
            // visible loosening are deliberate spacing that a plain restamp cannot recreate.
            const double MaximumRestampTightening1000 = 200D;
            const double MaximumRestampLoosening1000 = 60D;
            bool restampable = true;
            PdfFontResource? compositeFont = onUnmappableText is not null ? twoByteFontForResource?.Invoke(font) : null;
            bool requireCompleteOperands = compositeFont is not null;
            int strings = 0, totalBytes = 0, first = -1, last = -1;
            for (int index = 0; index < list.Count; index++) {
                if (list.IsString(index)) {
                    int length = list.StringLength(index);
                    if (length == 0) continue;
                    // Keep incomplete codes in their own operands instead of
                    // manufacturing a code from bytes of two adjacent strings.
                    if (requireCompleteOperands && compositeFont!.PredefinedCMap is null && (length & 1) != 0) return false;
                    strings++;
                    totalBytes = checked(totalBytes + length);
                    if (first < 0) first = index;
                    last = index;
                } else if (list.TryGetNumber(index, out double number)) {
                    if (double.IsNaN(number) || double.IsInfinity(number) || number > MaximumKerning1000 ||
                        -number > MaximumLoosening1000) return false;
                    if (number > MaximumRestampTightening1000 || -number > MaximumRestampLoosening1000) restampable = false;
                } else {
                    return false;
                }
            }
            if (strings < 2) return false;
            // The joined run is read only while it is shown, so arrays of one length are reused.
            byte[] bytes;
            double[] kerning;
            if (totalBytes < KernedRunScratchLengths) {
                bytes = GetRunScratch(ref kernedRunBytes, totalBytes);
                kerning = GetRunScratch(ref kernedRunKerning, totalBytes);
                Array.Clear(kerning, 0, kerning.Length);
            } else {
                bytes = new byte[totalBytes];
                kerning = new double[totalBytes];
            }
            int offset = 0;
            double pending = 0D;
            for (int index = first; index <= last; index++) {
                if (list.IsString(index)) {
                    int length = list.StringLength(index);
                    if (length == 0) continue;
                    if (offset > 0) kerning[offset - 1] += pending;
                    pending = 0D;
                    list.CopyStringTo(index, bytes, offset);
                    if (requireCompleteOperands && compositeFont!.PredefinedCMap is not null &&
                        !compositeFont.HasCompleteCompositeCodes(bytes, offset, length)) return false;
                    offset += length;
                } else if (list.TryGetNumber(index, out double number)) {
                    pending += -number / 1000.0 * size;
                }
            }
            Matrix2D previousTextMatrix = textMatrix;
            for (int index = 0; index < first; index++) {
                if (list.TryGetNumber(index, out double number)) MoveByTextArrayAdjustment(number);
            }
            if (!ShowTextRun(bytes, paintOrder, forceCannotRestamp: !restampable || first > 0 || last < list.Count - 1,
                kerningAfterByte: kerning, retryAsOperands: true)) {
                // The ordinary TJ loop replays the original strings and adjustments.
                textMatrix = previousTextMatrix;
                return false;
            }
            for (int index = last + 1; index < list.Count; index++) {
                if (list.TryGetNumber(index, out double number)) MoveByTextArrayAdjustment(number);
            }
            return true;
        }

        void MoveByTextArrayAdjustment(double number) {
            double delta = -number / 1000.0 * size;
            textMatrix = Matrix2D.Multiply(textMatrix, GetVerticalFont() != null
                ? Matrix2D.Translation(0D, delta)
                : Matrix2D.Translation(delta * hScale, 0D));
        }

        static string ToName(object o) { return o as string ?? string.Empty; }
        static byte[] ToBytes(object o) { return o as byte[] ?? Array.Empty<byte>(); }

        // A shown string is read only while its run is decoded, like a joined kerned run, so
        // strings of one length share a scratch array instead of materializing each operand.
        byte[] BorrowTextOperand(int index) {
            if (!args.IsString(index)) return ToBytes(args[index]);
            int length = args.StringLength(index);
            if (length == 0 || length >= KernedRunScratchLengths) return ToBytes(args[index]);
            byte[] scratch = GetRunScratch(ref kernedRunBytes, length);
            args.CopyStringTo(index, scratch, 0);
            return scratch;
        }
        void ApplyGraphicsStateResource(string name) {
            if (graphicsStates != null && graphicsStates.TryGetValue(name, out PdfPageGraphicsStateResource resource)) {
                fillOpacity = resource.FillOpacity ?? fillOpacity;
                strokeOpacity = resource.StrokeOpacity ?? strokeOpacity;
                strokeWidth = resource.StrokeWidth ?? strokeWidth;
                strokeLineCap = resource.StrokeLineCap.HasValue ? (int)resource.StrokeLineCap.Value : strokeLineCap;
                strokeLineJoin = resource.StrokeLineJoin.HasValue ? (int)resource.StrokeLineJoin.Value : strokeLineJoin;
                miterLimit = resource.StrokeMiterLimit ?? miterLimit;
                if (resource.StrokeDashPattern is PdfStrokeDashPattern dashPattern) {
                    strokeDashIdentity = string.Join(",", dashPattern.Array.Select(static value => value.ToString("R", CultureInfo.InvariantCulture))) + ":" + dashPattern.Phase.ToString("R", CultureInfo.InvariantCulture);
                }
                if (!string.IsNullOrEmpty(resource.FontResource) && resource.FontSize.HasValue) {
                    font = resource.FontResource!;
                    size = resource.FontSize.Value;
                }
                blendMode = resource.BlendMode ?? blendMode;
                if (resource.SoftMaskEnabled.HasValue) {
                    hasSoftMask = resource.SoftMaskEnabled == true && resource.SoftMask != null;
                }
                hasUnsupportedEffect = hasUnsupportedEffect ||
                    resource.HasUnsupportedBlendMode ||
                    resource.HasUnsupportedSoftMask ||
                    resource.HasUnsupportedTextRestampEffect;
                if (resource.RenderingIntent.HasValue) ApplyRenderingIntent(resource.RenderingIntent.Value);
            }
        }
        void ApplyRenderingIntent(OfficeIccRenderingIntent intent) {
            renderingIntent = intent;
            if (fillColorSelection != null) {
                fillColorResolved = fillColorSelection.TryConvert(intent, out OfficeColor selectedFill);
                if (fillColorResolved) {
                    fillColor = selectedFill;
                    fillColorSpace = fillColorSelection.ColorSpace;
                }
            }
            if (strokeColorSelection != null) {
                strokeColorResolved = strokeColorSelection.TryConvert(intent, out OfficeColor selectedStroke);
                if (strokeColorResolved) {
                    strokeColor = selectedStroke;
                    strokeColorSpace = strokeColorSelection.ColorSpace;
                }
            }
        }
        OfficeColor ApplyTextOpacity(OfficeColor color, bool useStrokePaint) {
            double? opacity = useStrokePaint ? strokeOpacity : fillOpacity;
            if (!opacity.HasValue) {
                return color;
            }

            return OfficeColor.FromRgba(color.R, color.G, color.B, (byte)Math.Round(color.A * Clamp01(opacity.Value)));
        }
        bool TryApplyFillColor(PdfPageColorSpace colorSpace, out OfficeColor color) =>
            PdfPaintColorSelection.TryCreate(args, colorSpace.WithDeviceDefault(colorSpaces), renderingIntent, buffers.Colors, out fillColorSelection, out color, outputIntentColorTransform);
        bool TryApplyStrokeColor(PdfPageColorSpace colorSpace, out OfficeColor color) =>
            PdfPaintColorSelection.TryCreate(args, colorSpace.WithDeviceDefault(colorSpaces), renderingIntent, buffers.Colors, out strokeColorSelection, out color, outputIntentColorTransform);
        bool TryReadColorSpace(string name, out PdfPageColorSpace colorSpace) {
            switch (name) {
                case "DeviceRGB":
                case "RGB":
                    colorSpace = PdfPageColorSpaceKind.DeviceRgb;
                    return true;
                case "DeviceCMYK":
                case "CMYK":
                    colorSpace = PdfPageColorSpaceKind.DeviceCmyk;
                    return true;
                case "DeviceGray":
                case "G":
                    colorSpace = PdfPageColorSpaceKind.DeviceGray;
                    return true;
                case "CalGray":
                    colorSpace = PdfPageColorSpaceKind.CalGray;
                    return true;
                case "CalRGB":
                    colorSpace = PdfPageColorSpaceKind.CalRgb;
                    return true;
                case "Lab":
                    colorSpace = PdfPageColorSpaceKind.Lab;
                    return true;
                default:
                    if (colorSpaces != null && colorSpaces.TryGetValue(name, out colorSpace)) {
                        return true;
                    }

                    colorSpace = PdfPageColorSpaceKind.DeviceGray;
                    return false;
            }
        }
        static double Clamp01(double value) => value < 0D ? 0D : value > 1D ? 1D : value;
        static int ReadTextRenderingMode(double value) {
            int mode = (int)Math.Round(value);
            return mode < 0 || mode > 7 ? 0 : mode;
        }
        static bool UsesStrokeTextPaint(int renderingMode) =>
            renderingMode is 1 or 2 or 5 or 6;

        static bool UsesFillTextPaint(int renderingMode) =>
            renderingMode is 0 or 2 or 4 or 6;

        static bool AddsTextToClippingPath(int renderingMode) =>
            renderingMode >= 4 && renderingMode <= 7;

        static double CalculateRotationDegrees(double x, double y) {
            if (Math.Abs(x) <= 0.000001D && Math.Abs(y) <= 0.000001D) {
                return 0D;
            }

            if (y == 0D && x > 0D) return 0D;
            double angle = Math.Atan2(y, x) * 180D / Math.PI;
            return Math.Abs(angle) <= 0.000001D ? 0D : angle;
        }

        // A capturing lambda here would move every local of a text run into a heap closure.
        static double[] ScaleAdvances(List<double> advances, double scale) {
            var scaled = new double[advances.Count];
            for (int index = 0; index < scaled.Length; index++) scaled[index] = advances[index] * scale;
            return scaled;
        }

        static bool ShouldUseWholeDecodedText(string chunkedText, string wholeDecoded) {
            if (string.IsNullOrEmpty(wholeDecoded)) {
                return false;
            }

            if (string.IsNullOrEmpty(chunkedText)) {
                return true;
            }

            return ContainsNonTextControl(chunkedText) && !ContainsNonTextControl(wholeDecoded);
        }

        static bool ContainsNonTextControl(string text) {
            for (int index = 0; index < text.Length; index++) {
                char ch = text[index];
                if (char.IsControl(ch) && ch != '\t' && ch != '\n' && ch != '\r') {
                    return true;
                }
            }

            return false;
        }

        // Helpers (left empty for future metrics)
        // NormalizeThinSpaces removed in favor of per-glyph join logic

        // Reports edge whitespace that NormalizeShatteredSpan removed without changing interior text,
        // when those characters end on decoded glyph boundaries.
        static bool TryGetPaintedEdgeWhitespace(string painted, string normalized, IReadOnlyList<int> glyphCharacterLengths,
            int leadingCharacters, out int leadingGlyphs, out int keptGlyphs) {
            leadingGlyphs = 0;
            keptGlyphs = 0;
            if (normalized.Length == 0 || normalized.Length >= painted.Length) return false;
            if (leadingCharacters + normalized.Length > painted.Length ||
                string.CompareOrdinal(painted, leadingCharacters, normalized, 0, normalized.Length) != 0) return false;
            int keptEnd = leadingCharacters + normalized.Length;
            for (int index = keptEnd; index < painted.Length; index++) {
                if (!char.IsWhiteSpace(painted[index])) return false;
            }

            int characterOffset = 0;
            while (characterOffset < leadingCharacters) {
                if (leadingGlyphs >= glyphCharacterLengths.Count) return false;
                characterOffset += glyphCharacterLengths[leadingGlyphs++];
            }
            if (characterOffset != leadingCharacters) return false;
            int glyphEnd = leadingGlyphs;
            while (characterOffset < keptEnd) {
                if (glyphEnd >= glyphCharacterLengths.Count) return false;
                characterOffset += glyphCharacterLengths[glyphEnd++];
            }
            if (characterOffset != keptEnd) return false;
            keptGlyphs = glyphEnd - leadingGlyphs;
            return keptGlyphs > 0;
        }

        static string TrimUnpaintedEdgeWhitespace(string painted, IReadOnlyList<int> glyphLengths,
            IReadOnlyList<byte[]> glyphBytes, string fontResource, Func<string, byte[], bool?>? isEmptyGlyph,
            out int leadingCharacters) {
            if (glyphBytes.Count != glyphLengths.Count || glyphLengths.Sum(static length => (long)length) != painted.Length) {
                leadingCharacters = 0;
                return painted;
            }
            int end = painted.Length;
            leadingCharacters = 0;
            int firstGlyph = 0;
            while (leadingCharacters < end && firstGlyph < glyphLengths.Count && glyphLengths[firstGlyph] == 1 &&
                   char.IsWhiteSpace(painted[leadingCharacters]) &&
                   (isEmptyGlyph?.Invoke(fontResource, glyphBytes[firstGlyph]) ?? true)) {
                leadingCharacters++;
                firstGlyph++;
            }
            int lastGlyph = glyphLengths.Count - 1;
            while (end > leadingCharacters && lastGlyph >= firstGlyph && glyphLengths[lastGlyph] == 1 &&
                   char.IsWhiteSpace(painted[end - 1]) &&
                   (isEmptyGlyph?.Invoke(fontResource, glyphBytes[lastGlyph]) ?? true)) {
                end--;
                lastGlyph--;
            }
            return painted.Substring(leadingCharacters, end - leadingCharacters);
        }

        // A logical run keeps its origin and whole advance when only trailing whitespace was trimmed from its text, but
        // its characters measure just the glyphs they name: in a run such as "e " the "e" keeps its own width and the
        // space stays a gap between words for selection and hit testing.
        static IReadOnlyList<double>? GetTrailingTrimmedAdvances(string painted, string kept, IReadOnlyList<double>? advances) {
            if (advances is null || advances.Count != painted.Length || kept.Length == 0 || kept.Length >= painted.Length ||
                string.CompareOrdinal(painted, 0, kept, 0, kept.Length) != 0) return null;
            for (int index = kept.Length; index < painted.Length; index++) {
                if (!char.IsWhiteSpace(painted[index])) return null;
            }
            return advances.Take(kept.Length).ToArray();
        }

        static string NormalizeShatteredSpan(string s) {
            if (string.IsNullOrEmpty(s)) return s;
            string collapsed = TextLayoutEngine.CollapseWhitespace(s);
            return collapsed.Length == 0 ? " " : collapsed;
        }

        // Text loses edge and repeated white space, so the glyphs are matched to what is left of it.
        static IReadOnlyList<int>? GetVisualGlyphLengths(List<string> glyphs, string text) {
            var lengths = new List<int>(glyphs.Count);
            int offset = 0;
            foreach (string glyph in glyphs) {
                int start = offset;
                foreach (char character in glyph) {
                    if (char.IsWhiteSpace(character)) {
                        // Any white space stands for the space kept in its place.
                        if (offset < text.Length && char.IsWhiteSpace(text[offset])) offset++;
                    } else if (offset < text.Length && text[offset] == character) offset++;
                    else return null;
                }
                if (offset > start) lengths.Add(offset - start);
            }
            return offset == text.Length && lengths.Count > 1 ? lengths : null;
        }

        static IReadOnlyList<int>? GetEmbeddedLineBreakCounts(string source, int normalizedLength) {
            if (source.IndexOf('\n') < 0 && source.IndexOf('\r') < 0 &&
                source.IndexOf('\u2028') < 0 && source.IndexOf('\u2029') < 0) return null;
            var breaks = new int[normalizedLength];
            int outputIndex = 0;
            bool sawText = false;
            for (int index = 0; index < source.Length;) {
                if (!char.IsWhiteSpace(source[index])) {
                    sawText = true;
                    outputIndex++;
                    index++;
                    continue;
                }
                int lineBreakCount = 0;
                while (index < source.Length && char.IsWhiteSpace(source[index])) {
                    if (source[index] == '\r' && index + 1 < source.Length && source[index + 1] == '\n') {
                        lineBreakCount++;
                        index += 2;
                        continue;
                    }
                    if (source[index] is '\r' or '\n' or '\u2028' or '\u2029') lineBreakCount++;
                    index++;
                }
                if (sawText && index < source.Length && outputIndex < breaks.Length) {
                    breaks[outputIndex++] = lineBreakCount;
                }
            }
            return breaks;
        }
    }

    // Runs are decoded glyph by glyph, so most calls see one character and no ligature.
    private static string NormalizeDecodedGlyphText(string text) =>
        !ContainsLatinLigature(text)
            ? text
            : text
                .Replace("\uFB00", "ff")
                .Replace("\uFB01", "fi")
                .Replace("\uFB02", "fl")
                .Replace("\uFB03", "ffi")
                .Replace("\uFB04", "ffl");

    private static bool ContainsLatinLigature(string text) {
        for (int index = 0; index < text.Length; index++) {
            if (text[index] is >= '\uFB00' and <= '\uFB04') return true;
        }
        return false;
    }

    private const int KernedRunScratchLengths = 512;

    // Most runs are short, so the table of arrays by length starts small and grows to the longest run.
    private static T[] GetRunScratch<T>(ref T[]?[]? arraysByLength, int length) {
        if (arraysByLength is null || length >= arraysByLength.Length) {
            int lengths = Math.Max(32, arraysByLength?.Length ?? 0);
            while (lengths <= length) lengths *= 2;
            Array.Resize(ref arraysByLength, lengths);
        }
        return arraysByLength![length] ??= new T[length];
    }

    private static bool IsNullOrEmptyDecodedGlyph(string? value) {
        if (string.IsNullOrEmpty(value)) return true;
        for (int index = 0; index < value!.Length; index++) {
            if (value[index] != '\0') return false;
        }
        return true;
    }

    public static List<FormInvocation> ExtractFormInvocations(
        PdfContentSource content,
        PdfPageOptionalContentVisibility? optionalContentVisibility = null,
        double paintOrderBase = 0D,
        double paintOrderScale = 1D,
        double paintOrderOffset = 0D,
        IReadOnlyDictionary<string, PdfPageGraphicsStateResource>? graphicsStates = null,
        IReadOnlyDictionary<string, PdfPageColorSpace>? colorSpaces = null,
        double pageHeight = 0D,
        OfficeColor? initialFillColor = null,
        PdfPageColorSpace initialFillColorSpace = default,
        OfficeColor? initialStrokeColor = null,
        PdfPageColorSpace initialStrokeColorSpace = default,
        double? initialFillOpacity = null,
        double? initialStrokeOpacity = null,
        int initialTextRenderingMode = 0,
        PdfPageClipPath? initialClipPath = null,
        bool initialUnsupportedEffect = false,
        System.Func<string, int?>? mcidForProperty = null,
        int maxOperations = PdfReadLimits.DefaultMaxContentOperations,
        int maxNestingDepth = PdfReadLimits.DefaultMaxContentNestingDepth,
        int maxOperands = PdfReadLimits.DefaultMaxContentOperands,
        PdfTextClippingBudget? textClippingBudget = null,
        OfficeIccRenderingIntent initialRenderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfPaintColorSelection? initialFillColorSelection = null,
        PdfPaintColorSelection? initialStrokeColorSelection = null,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null,
        Func<string, int>? inlineImageComponentCount = null,
        Func<PdfArray, int>? inlineImageArrayComponentCount = null,
        Action? cancellationCheck = null,
        PdfTextStateSnapshot? initialTextState = null,
        double initialStrokeWidth = 1D, int initialStrokeLineJoin = 0, double initialMiterLimit = 10D,
        bool initialFillColorResolved = true, bool initialStrokeColorResolved = true, string initialStrokeDashIdentity = "[]:0", int initialStrokeLineCap = 0,
        int maxGraphicsStateDepth = PdfReadLimits.DefaultMaxGraphicsStateDepth) {
        FormInvocationCollector collector = CreateFormInvocationCollector(
            optionalContentVisibility: optionalContentVisibility,
            paintOrderBase: paintOrderBase,
            paintOrderScale: paintOrderScale,
            paintOrderOffset: paintOrderOffset,
            graphicsStates: graphicsStates,
            colorSpaces: colorSpaces,
            pageHeight: pageHeight,
            initialFillColor: initialFillColor,
            initialFillColorSpace: initialFillColorSpace,
            initialStrokeColor: initialStrokeColor,
            initialStrokeColorSpace: initialStrokeColorSpace,
            initialFillOpacity: initialFillOpacity,
            initialStrokeOpacity: initialStrokeOpacity,
            initialTextRenderingMode: initialTextRenderingMode,
            initialClipPath: initialClipPath,
            initialUnsupportedEffect: initialUnsupportedEffect,
            mcidForProperty: mcidForProperty,
            maxOperations: maxOperations,
            maxNestingDepth: maxNestingDepth,
            maxOperands: maxOperands,
            textClippingBudget: textClippingBudget,
            initialRenderingIntent: initialRenderingIntent,
            initialFillColorSelection: initialFillColorSelection,
            initialStrokeColorSelection: initialStrokeColorSelection,
            outputIntentColorTransform: outputIntentColorTransform,
            inlineImageComponentCount: inlineImageComponentCount,
            inlineImageArrayComponentCount: inlineImageArrayComponentCount,
            cancellationCheck: cancellationCheck,
            initialTextState: initialTextState,
            initialStrokeWidth: initialStrokeWidth,
            initialStrokeLineJoin: initialStrokeLineJoin,
            initialMiterLimit: initialMiterLimit,
            initialFillColorResolved: initialFillColorResolved,
            initialStrokeColorResolved: initialStrokeColorResolved,
            initialStrokeDashIdentity: initialStrokeDashIdentity,
            initialStrokeLineCap: initialStrokeLineCap);
        PdfContentStreamInterpreter.Interpret(content, maxOperations, collector.VisitBorrowed,
            inlineImageComponentCount: inlineImageComponentCount, maxNestingDepth: maxNestingDepth, maxOperands: maxOperands,
            inlineImageArrayComponentCount: inlineImageArrayComponentCount, operandBuffer: collector.Operands,
            maxGraphicsStateDepth: maxGraphicsStateDepth);
        return collector.Invocations;
    }

    /// <summary>
    /// Creates the form-invocation state machine without driving a tokenizer, so text interpretation
    /// can feed it the operations of its own pass instead of tokenizing the content a second time.
    /// </summary>
    internal static FormInvocationCollector CreateFormInvocationCollector(
        PdfPageOptionalContentVisibility? optionalContentVisibility = null,
        double paintOrderBase = 0D,
        double paintOrderScale = 1D,
        double paintOrderOffset = 0D,
        IReadOnlyDictionary<string, PdfPageGraphicsStateResource>? graphicsStates = null,
        IReadOnlyDictionary<string, PdfPageColorSpace>? colorSpaces = null,
        double pageHeight = 0D,
        OfficeColor? initialFillColor = null,
        PdfPageColorSpace initialFillColorSpace = default,
        OfficeColor? initialStrokeColor = null,
        PdfPageColorSpace initialStrokeColorSpace = default,
        double? initialFillOpacity = null,
        double? initialStrokeOpacity = null,
        int initialTextRenderingMode = 0,
        PdfPageClipPath? initialClipPath = null,
        bool initialUnsupportedEffect = false,
        System.Func<string, int?>? mcidForProperty = null,
        int maxOperations = PdfReadLimits.DefaultMaxContentOperations,
        int maxNestingDepth = PdfReadLimits.DefaultMaxContentNestingDepth,
        int maxOperands = PdfReadLimits.DefaultMaxContentOperands,
        PdfTextClippingBudget? textClippingBudget = null,
        OfficeIccRenderingIntent initialRenderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfPaintColorSelection? initialFillColorSelection = null,
        PdfPaintColorSelection? initialStrokeColorSelection = null,
        PdfOutputIntentColorTransform? outputIntentColorTransform = null,
        Func<string, int>? inlineImageComponentCount = null,
        Func<PdfArray, int>? inlineImageArrayComponentCount = null,
        Action? cancellationCheck = null,
        PdfTextStateSnapshot? initialTextState = null,
        double initialStrokeWidth = 1D, int initialStrokeLineJoin = 0, double initialMiterLimit = 10D,
        bool initialFillColorResolved = true, bool initialStrokeColorResolved = true, string initialStrokeDashIdentity = "[]:0", int initialStrokeLineCap = 0) {
        textClippingBudget ??= new PdfTextClippingBudget();
        var invocations = new List<FormInvocation>();
        Matrix2D ctm = Matrix2D.Identity;
        OfficeColor fillColor = initialFillColor ?? OfficeColor.Black;
        PdfPageColorSpace fillColorSpace = initialFillColorSpace;
        OfficeColor strokeColor = initialStrokeColor ?? OfficeColor.Black;
        PdfPageColorSpace strokeColorSpace = initialStrokeColorSpace;
        double? fillOpacity = initialFillOpacity;
        double? strokeOpacity = initialStrokeOpacity;
        double strokeWidth = initialStrokeWidth;
        int strokeLineCap = initialStrokeLineCap;
        int strokeLineJoin = initialStrokeLineJoin;
        double miterLimit = initialMiterLimit;
        PdfTextStateSnapshot startingTextState = initialTextState ??
            PdfTextStateSnapshot.Default.WithTextRenderingMode(initialTextRenderingMode);
        PdfTextStateSnapshot textState = startingTextState;
        int textRenderingMode = ReadTextRenderingMode(startingTextState.TextRenderingMode);
        PdfPageClipPath? clipPath = initialClipPath;
        bool hasUnsupportedEffect = initialUnsupportedEffect;
        bool strokeColorResolved = initialStrokeColorResolved && initialStrokeColorSpace.Kind != PdfPageColorSpaceKind.Pattern;
        string strokeDashIdentity = initialStrokeDashIdentity;
        bool fillColorResolved = initialFillColorResolved && initialFillColorSpace.Kind != PdfPageColorSpaceKind.Pattern;
        OfficeIccRenderingIntent renderingIntent = initialRenderingIntent;
        PdfPaintColorSelection? fillColorSelection = initialFillColorSelection;
        PdfPaintColorSelection? strokeColorSelection = initialStrokeColorSelection;
        if (fillColorSelection != null) {
            fillColorResolved = fillColorSelection.TryConvert(renderingIntent, out OfficeColor selectedFillColor);
            if (fillColorResolved) {
                fillColor = selectedFillColor;
                fillColorSpace = fillColorSelection.ColorSpace;
            }
        } else if (!initialFillColor.HasValue && outputIntentColorTransform != null &&
            PdfPaintColorSelection.TryCreateDefaultBlack(renderingIntent, outputIntentColorTransform, out fillColorSelection, out OfficeColor defaultFillColor)) {
            fillColor = defaultFillColor;
            fillColorSpace = PdfPageColorSpaceKind.DeviceGray;
        }
        if (strokeColorSelection != null) {
            strokeColorResolved = strokeColorSelection.TryConvert(renderingIntent, out OfficeColor selectedStrokeColor);
            if (strokeColorResolved) {
                strokeColor = selectedStrokeColor;
                strokeColorSpace = strokeColorSelection.ColorSpace;
            }
        } else if (!initialStrokeColor.HasValue && outputIntentColorTransform != null &&
            PdfPaintColorSelection.TryCreateDefaultBlack(renderingIntent, outputIntentColorTransform, out strokeColorSelection, out OfficeColor defaultStrokeColor)) {
            strokeColor = defaultStrokeColor;
            strokeColorSpace = PdfPageColorSpaceKind.DeviceGray;
        }
        OfficeColor effectiveInitialFillColor = fillColor;
        PdfPageColorSpace effectiveInitialFillColorSpace = fillColorSpace;
        OfficeColor effectiveInitialStrokeColor = strokeColor;
        PdfPageColorSpace effectiveInitialStrokeColorSpace = strokeColorSpace;
        PdfPaintColorSelection? effectiveInitialFillColorSelection = fillColorSelection;
        PdfPaintColorSelection? effectiveInitialStrokeColorSelection = strokeColorSelection;
        var clipPathBuilder = new PdfPageClipPathBuilder(pageHeight);
        var gstack = new TextGraphicsStateStack();
        var textStateStack = new Stack<PdfTextStateSnapshot>();
        var hiddenContentStack = new Stack<bool>();
        var unsupportedRestampContentStack = new Stack<bool>();
        var artifactContentStack = new Stack<bool>();
        var args = new PdfContentOperands();

        Action<PdfContentOperation> visit = operation => {
            cancellationCheck?.Invoke();
            double paintOrder = GetPaintOrder(operation.OperatorOffset);
            string op = operation.Name;
            switch (op) {
                case "q":
                    gstack.Push(new TextGraphicsState(ctm, string.Empty, 0D, 0D, 0D, 0D, 1D, 0D, fillColor, fillColorSpace, strokeColor, strokeColorSpace, fillOpacity, strokeOpacity, textRenderingMode, clipPath, hasUnsupportedEffect: hasUnsupportedEffect, fillColorResolved: fillColorResolved, renderingIntent: renderingIntent, fillColorSelection: fillColorSelection, strokeColorSelection: strokeColorSelection, strokeWidth: strokeWidth, strokeLineCap: strokeLineCap, strokeLineJoin: strokeLineJoin, miterLimit: miterLimit, strokeColorResolved: strokeColorResolved, strokeDashIdentity: strokeDashIdentity));
                    textStateStack.Push(textState);
                    args.Clear();
                    break;
                case "Q":
                    if (gstack.Count > 0) {
                        ref readonly TextGraphicsState state = ref gstack.Top;
                        ctm = state.Ctm;
                        fillColor = state.FillColor;
                        fillColorSpace = state.FillColorSpace;
                        strokeColor = state.StrokeColor;
                        strokeColorSpace = state.StrokeColorSpace;
                        fillOpacity = state.FillOpacity;
                        strokeOpacity = state.StrokeOpacity;
                        strokeWidth = state.StrokeWidth;
                        strokeLineCap = state.StrokeLineCap;
                        strokeLineJoin = state.StrokeLineJoin;
                        miterLimit = state.MiterLimit;
                        textRenderingMode = state.TextRenderingMode;
                        clipPath = state.ClipPath;
                        hasUnsupportedEffect = state.HasUnsupportedEffect;
                        fillColorResolved = state.FillColorResolved;
                        strokeColorResolved = state.StrokeColorResolved;
                        strokeDashIdentity = state.StrokeDashIdentity;
                        renderingIntent = state.RenderingIntent;
                        fillColorSelection = state.FillColorSelection;
                        strokeColorSelection = state.StrokeColorSelection;
                        gstack.DiscardTop();
                        textState = textStateStack.Count > 0 ? textStateStack.Pop() : startingTextState;
                    } else {
                        ctm = Matrix2D.Identity;
                        fillColor = effectiveInitialFillColor;
                        fillColorSpace = effectiveInitialFillColorSpace;
                        strokeColor = effectiveInitialStrokeColor;
                        strokeColorSpace = effectiveInitialStrokeColorSpace;
                        fillOpacity = initialFillOpacity;
                        strokeOpacity = initialStrokeOpacity;
                        strokeWidth = initialStrokeWidth;
                        strokeLineCap = initialStrokeLineCap;
                        strokeLineJoin = initialStrokeLineJoin;
                        miterLimit = initialMiterLimit;
                        textState = startingTextState;
                        textRenderingMode = ReadTextRenderingMode(startingTextState.TextRenderingMode);
                        clipPath = initialClipPath;
                        hasUnsupportedEffect = initialUnsupportedEffect;
                        fillColorResolved = initialFillColorResolved && effectiveInitialFillColorSpace.Kind != PdfPageColorSpaceKind.Pattern;
                        strokeColorResolved = initialStrokeColorResolved && effectiveInitialStrokeColorSpace.Kind != PdfPageColorSpaceKind.Pattern;
                        strokeDashIdentity = initialStrokeDashIdentity;
                        renderingIntent = initialRenderingIntent;
                        fillColorSelection = effectiveInitialFillColorSelection;
                        strokeColorSelection = effectiveInitialStrokeColorSelection;
                    }

                    args.Clear();
                    break;
                case "Tf" when args.Count >= 2:
                    textState = textState.WithFont(
                        ToName(args[args.Count - 2]),
                        args.NumberOrZero(args.Count - 1));
                    args.Clear();
                    break;
                case "Tc" when args.Count >= 1:
                    textState = textState.WithCharacterSpacing(args.NumberOrZero(args.Count - 1));
                    args.Clear();
                    break;
                case "Tw" when args.Count >= 1:
                    textState = textState.WithWordSpacing(args.NumberOrZero(args.Count - 1));
                    args.Clear();
                    break;
                case "Tz" when args.Count >= 1:
                    textState = textState.WithHorizontalScaling(args.NumberOrZero(args.Count - 1) / 100D);
                    args.Clear();
                    break;
                case "TL" when args.Count >= 1:
                    textState = textState.WithLeading(args.NumberOrZero(args.Count - 1));
                    args.Clear();
                    break;
                case "TD" when args.Count >= 2:
                    textState = textState.WithLeading(-args.NumberOrZero(args.Count - 1));
                    args.Clear();
                    break;
                case "Ts" when args.Count >= 1:
                    textState = textState.WithTextRise(args.NumberOrZero(args.Count - 1));
                    args.Clear();
                    break;
                case "\"" when args.Count >= 3:
                    textState = textState
                        .WithWordSpacing(args.NumberOrZero(args.Count - 3))
                        .WithCharacterSpacing(args.NumberOrZero(args.Count - 2));
                    args.Clear();
                    break;
                case "cm":
                    if (args.Count >= 6) {
                        var m2 = new Matrix2D(
                            args.NumberOrZero(args.Count - 6),
                            args.NumberOrZero(args.Count - 5),
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                        ctm = Matrix2D.Multiply(ctm, m2);
                    }
                    args.Clear();
                    break;
                case "re":
                    if (args.Count >= 4) {
                        clipPathBuilder.AddRectanglePath(
                            ctm,
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "m":
                    if (args.Count >= 2) {
                        clipPathBuilder.MoveTo(ctm, args.NumberOrZero(args.Count - 2), args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "l":
                    if (args.Count >= 2) {
                        clipPathBuilder.LineTo(ctm, args.NumberOrZero(args.Count - 2), args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "c":
                    if (args.Count >= 6) {
                        clipPathBuilder.CubicTo(
                            ctm,
                            args.NumberOrZero(args.Count - 6),
                            args.NumberOrZero(args.Count - 5),
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "v":
                    if (args.Count >= 4) {
                        clipPathBuilder.CubicToWithCurrentFirstControl(
                            ctm,
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "y":
                    if (args.Count >= 4) {
                        clipPathBuilder.CubicToWithEndSecondControl(
                            ctm,
                            args.NumberOrZero(args.Count - 4),
                            args.NumberOrZero(args.Count - 3),
                            args.NumberOrZero(args.Count - 2),
                            args.NumberOrZero(args.Count - 1));
                    }

                    args.Clear();
                    break;
                case "h":
                    clipPathBuilder.ClosePath();
                    args.Clear();
                    break;
                case "W":
                case "W*":
                    if (!clipPathBuilder.TryCreateClipPath(op == "W*" ? OfficeFillRule.EvenOdd : OfficeFillRule.NonZero, out PdfPageClipPath parsedClipPath)) {
                        // Form invocations inherit the same empty text clip as
                        // direct text, including across nested graphics states.
                        parsedClipPath = PdfPageClipPath.Rectangle(0D, 0D, 0D, 0D);
                    }
                    clipPath = textClippingBudget.ResolveActiveClip(clipPath, parsedClipPath);

                    args.Clear();
                    break;
                case "n":
                    clipPathBuilder.Clear();
                    args.Clear();
                    break;
                case "f":
                case "F":
                case "f*":
                case "S":
                case "B":
                case "B*":
                    clipPathBuilder.Clear();
                    args.Clear();
                    break;
                case "s":
                case "b":
                case "b*":
                    clipPathBuilder.ClosePath();
                    clipPathBuilder.Clear();
                    args.Clear();
                    break;
                case "d": strokeDashIdentity = BuildStrokeDashIdentity(args); args.Clear(); break;
                case "w": if (args.Count >= 1) strokeWidth = args.NumberOrZero(args.Count - 1); args.Clear(); break;
                case "J": if (args.Count >= 1) strokeLineCap = (int)args.NumberOrZero(args.Count - 1); args.Clear(); break;
                case "j": if (args.Count >= 1) strokeLineJoin = (int)args.NumberOrZero(args.Count - 1); args.Clear(); break;
                case "M": if (args.Count >= 1) miterLimit = args.NumberOrZero(args.Count - 1); args.Clear(); break;
                case "gs":
                    if (args.Count >= 1) {
                        ApplyGraphicsStateResource(ToName(args[args.Count - 1]));
                    }

                    args.Clear();
                    break;
                case "ri":
                    if (args.Count == 1 && args[0] is string renderingIntentName) {
                        ApplyRenderingIntent(PdfRenderingIntentResolver.FromName(renderingIntentName));
                    } else {
                        hasUnsupportedEffect = true;
                    }
                    args.Clear();
                    break;
                case "cs":
                    fillColorSelection = null;
                    if (args.Count >= 1 && TryReadColorSpace(ToName(args[args.Count - 1]), out PdfPageColorSpace parsedColorSpace)) {
                        fillColorSpace = parsedColorSpace;
                        fillColorResolved = PdfPaintColorSelection.TryCreateInitial(parsedColorSpace, renderingIntent,
                            outputIntentColorTransform, out fillColorSelection, out OfficeColor initialSpaceFill);
                        if (fillColorResolved) fillColor = initialSpaceFill;
                    } else {
                        fillColorSpace = PdfPageColorSpaceKind.Pattern;
                        fillColorResolved = false;
                    }

                    args.Clear();
                    break;
                case "CS":
                    strokeColorSelection = null;
                    if (args.Count >= 1 && TryReadColorSpace(ToName(args[args.Count - 1]), out PdfPageColorSpace parsedStrokeColorSpace)) {
                        strokeColorSpace = parsedStrokeColorSpace;
                        strokeColorResolved = PdfPaintColorSelection.TryCreateInitial(parsedStrokeColorSpace, renderingIntent,
                            outputIntentColorTransform, out strokeColorSelection, out OfficeColor initialSpaceStroke);
                        if (strokeColorResolved) strokeColor = initialSpaceStroke;
                    } else {
                        strokeColorSpace = PdfPageColorSpaceKind.Pattern;
                        strokeColorResolved = false;
                    }

                    args.Clear();
                    break;
                case "rg":
                    if (args.Count >= 3) {
                        SetDirectFillColor(PdfPageColorSpaceKind.DeviceRgb);
                        fillColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "RG":
                    if (args.Count >= 3) {
                        SetDirectStrokeColor(PdfPageColorSpaceKind.DeviceRgb);
                    }

                    args.Clear();
                    break;
                case "g":
                    if (args.Count >= 1) {
                        SetDirectFillColor(PdfPageColorSpaceKind.DeviceGray);
                        fillColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "G":
                    if (args.Count >= 1) {
                        SetDirectStrokeColor(PdfPageColorSpaceKind.DeviceGray);
                    }

                    args.Clear();
                    break;
                case "k":
                    if (args.Count >= 4) {
                        SetDirectFillColor(PdfPageColorSpaceKind.DeviceCmyk);
                        fillColorResolved = true;
                    }

                    args.Clear();
                    break;
                case "K":
                    if (args.Count >= 4) {
                        SetDirectStrokeColor(PdfPageColorSpaceKind.DeviceCmyk);
                    }

                    args.Clear();
                    break;
                case "sc":
                case "scn":
                    fillColorResolved = PdfPaintColorSelection.TryCreate(args, fillColorSpace.WithDeviceDefault(colorSpaces), renderingIntent, out fillColorSelection, out OfficeColor parsedFillColor, outputIntentColorTransform);
                    if (fillColorResolved) fillColor = parsedFillColor;

                    args.Clear();
                    break;
                case "SC":
                case "SCN":
                    strokeColorResolved = PdfPaintColorSelection.TryCreate(args, strokeColorSpace.WithDeviceDefault(colorSpaces), renderingIntent, out strokeColorSelection, out OfficeColor parsedStrokeColor, outputIntentColorTransform);
                    if (strokeColorResolved) strokeColor = parsedStrokeColor;

                    args.Clear();
                    break;
                case "Tr":
                    if (args.Count >= 1) {
                        textRenderingMode = ReadTextRenderingMode(args.NumberOrZero(args.Count - 1));
                        textState = textState.WithTextRenderingMode(textRenderingMode);
                    }

                    args.Clear();
                    break;
                case "Do":
                    if (!HasHiddenContent() && args.Count >= 1) {
                        string name = ToName(args[args.Count - 1]);
                        if (!string.IsNullOrEmpty(name)) {
                            invocations.Add(new FormInvocation(
                                name,
                                ctm,
                                paintOrder,
                                fillColor,
                                fillColorSpace,
                                strokeColor,
                                strokeColorSpace,
                                fillOpacity,
                                strokeOpacity,
                                textRenderingMode,
                                clipPath,
                                operation.OperatorOffset,
                                hasUnsupportedEffect || HasUnsupportedRestampContent(),
                                fillColorResolved,
                                renderingIntent,
                                fillColorSelection,
                                strokeColorSelection,
                                textState: textState,
                                isArtifactContent: HasArtifactContent(), strokeWidth: strokeWidth, strokeLineCap: strokeLineCap, strokeLineJoin: strokeLineJoin, miterLimit: miterLimit, strokeColorResolved: strokeColorResolved, strokeDashIdentity: strokeDashIdentity));
                        }
                    }
                    args.Clear();
                    break;
                case "BDC":
                    hiddenContentStack.Push(
                        operation.HasInvalidOperands ||
                        IsHiddenOptionalContent(
                            args.Count > 1 ? args[args.Count - 2] : null,
                            args.Count > 0 ? args[args.Count - 1] : null));
                    unsupportedRestampContentStack.Push(
                        operation.HasInvalidOperands ||
                        IsOptionalContentTag(args.Count > 1 ? args[args.Count - 2] : null) ||
                        GetMcid(args.Count > 0 ? args[args.Count - 1] : null).HasValue);
                    artifactContentStack.Push(
                        operation.HasInvalidOperands ||
                        IsArtifactTag(args.Count > 1 ? args[args.Count - 2] : null));
                    args.Clear();
                    break;
                case "BMC":
                    hiddenContentStack.Push(operation.HasInvalidOperands);
                    unsupportedRestampContentStack.Push(operation.HasInvalidOperands);
                    artifactContentStack.Push(
                        operation.HasInvalidOperands ||
                        IsArtifactTag(args.Count > 0 ? args[args.Count - 1] : null));
                    args.Clear();
                    break;
                case "EMC":
                    if (hiddenContentStack.Count > 0) {
                        hiddenContentStack.Pop();
                    }
                    if (unsupportedRestampContentStack.Count > 0) unsupportedRestampContentStack.Pop();
                    if (artifactContentStack.Count > 0) artifactContentStack.Pop();

                    args.Clear();
                    break;
                default:
                    args.Clear();
                    break;
            }
        };

        return new FormInvocationCollector(invocations, args, visit);

        double GetPaintOrder(int operatorIndex) => paintOrderBase + ((operatorIndex + paintOrderOffset) * paintOrderScale);

        bool HasHiddenContent() {
            foreach (bool hidden in hiddenContentStack) {
                if (hidden) {
                    return true;
                }
            }

            return false;
        }

        bool HasUnsupportedRestampContent() {
            foreach (bool unsupported in unsupportedRestampContentStack) if (unsupported) return true;
            return false;
        }

        bool HasArtifactContent() {
            foreach (bool artifact in artifactContentStack) if (artifact) return true;
            return false;
        }

        int? GetMcid(object? propertyObject) {
            if (propertyObject is string propertyName) return mcidForProperty?.Invoke(propertyName);
            if (propertyObject is not PdfContentDictionary dictionary || !dictionary.Items.TryGetValue("MCID", out object? value)) return null;
            return TryGetMcid(value);
        }

        static bool IsOptionalContentTag(object? tag) =>
            tag is string name && string.Equals(name, "OC", StringComparison.Ordinal);

        static bool IsArtifactTag(object? tag) =>
            tag is string name && string.Equals(name, "Artifact", StringComparison.Ordinal);

        bool IsHiddenOptionalContent(object? tag, object? property) =>
            tag is string tagName &&
            string.Equals(tagName, "OC", StringComparison.Ordinal) &&
            ((property is string propertyName &&
                optionalContentVisibility?.IsHidden(propertyName) == true) ||
             (property is PdfInlineOptionalContentReferences references &&
                optionalContentVisibility?.IsHidden(references) == true) ||
             (property is PdfContentDictionary dictionary &&
                dictionary.OptionalContentReferences is not null &&
                optionalContentVisibility?.IsHidden(dictionary.OptionalContentReferences) == true));

        void ApplyGraphicsStateResource(string name) {
            if (graphicsStates == null || !graphicsStates.TryGetValue(name, out PdfPageGraphicsStateResource resource)) {
                return;
            }

            if (!string.IsNullOrEmpty(resource.FontResource) && resource.FontSize.HasValue) {
                textState = textState.WithFont(resource.FontResource!, resource.FontSize.Value);
            }
            fillOpacity = resource.FillOpacity ?? fillOpacity;
            strokeOpacity = resource.StrokeOpacity ?? strokeOpacity;
            if (resource.StrokeDashPattern is PdfStrokeDashPattern dash)
                strokeDashIdentity = string.Join(",", dash.Array.Select(static value => value.ToString("R", CultureInfo.InvariantCulture))) + ":" + dash.Phase.ToString("R", CultureInfo.InvariantCulture);
            strokeWidth = resource.StrokeWidth ?? strokeWidth;
            strokeLineCap = resource.StrokeLineCap.HasValue ? (int)resource.StrokeLineCap.Value : strokeLineCap;
            strokeLineJoin = resource.StrokeLineJoin.HasValue ? (int)resource.StrokeLineJoin.Value : strokeLineJoin;
            miterLimit = resource.StrokeMiterLimit ?? miterLimit;
            hasUnsupportedEffect = hasUnsupportedEffect ||
                resource.HasUnsupportedBlendMode ||
                resource.HasUnsupportedSoftMask ||
                resource.HasUnsupportedTextRestampEffect ||
                resource.BlendMode is OfficeBlendMode mode && mode != OfficeBlendMode.Normal ||
                resource.SoftMask != null;
            if (resource.RenderingIntent.HasValue) ApplyRenderingIntent(resource.RenderingIntent.Value);
        }

        void ApplyRenderingIntent(OfficeIccRenderingIntent intent) {
            renderingIntent = intent;
            if (fillColorSelection != null) {
                fillColorResolved = fillColorSelection.TryConvert(intent, out OfficeColor convertedFill);
                if (fillColorResolved) fillColor = convertedFill;
            }
            if (strokeColorSelection != null) {
                strokeColorResolved = strokeColorSelection.TryConvert(intent, out OfficeColor convertedStroke);
                if (strokeColorResolved) strokeColor = convertedStroke;
            }
        }

        void SetDirectFillColor(PdfPageColorSpace colorSpace) {
            fillColorSelection = null;
            if (PdfPaintColorSelection.TryCreate(args, colorSpace.WithDeviceDefault(colorSpaces), renderingIntent, out PdfPaintColorSelection? selection, out OfficeColor color, outputIntentColorTransform)) {
                fillColorSelection = selection;
                fillColor = color;
                fillColorSpace = colorSpace;
            }
        }

        void SetDirectStrokeColor(PdfPageColorSpace colorSpace) {
            strokeColorSelection = null;
            strokeColorResolved = false;
            if (PdfPaintColorSelection.TryCreate(args, colorSpace.WithDeviceDefault(colorSpaces), renderingIntent, out PdfPaintColorSelection? selection, out OfficeColor color, outputIntentColorTransform)) {
                strokeColorSelection = selection;
                strokeColorResolved = true;
                strokeColor = color;
                strokeColorSpace = colorSpace;
            }
        }

        bool TryReadColorSpace(string name, out PdfPageColorSpace colorSpace) {
            switch (name) {
                case "DeviceRGB":
                case "RGB":
                    colorSpace = PdfPageColorSpaceKind.DeviceRgb;
                    return true;
                case "DeviceCMYK":
                case "CMYK":
                    colorSpace = PdfPageColorSpaceKind.DeviceCmyk;
                    return true;
                case "DeviceGray":
                case "G":
                    colorSpace = PdfPageColorSpaceKind.DeviceGray;
                    return true;
                case "CalGray":
                    colorSpace = PdfPageColorSpaceKind.CalGray;
                    return true;
                case "CalRGB":
                    colorSpace = PdfPageColorSpaceKind.CalRgb;
                    return true;
                case "Lab":
                    colorSpace = PdfPageColorSpaceKind.Lab;
                    return true;
                default:
                    if (colorSpaces != null && colorSpaces.TryGetValue(name, out colorSpace)) {
                        return true;
                    }

                    colorSpace = PdfPageColorSpaceKind.DeviceGray;
                    return false;
            }
        }

        static int ReadTextRenderingMode(double value) {
            int mode = (int)Math.Round(value);
            return mode < 0 || mode > 7 ? 0 : mode;
        }

        static string ToName(object o) => o as string ?? string.Empty;
    }

    private static int? TryGetMcid(object? value) {
        switch (value) {
            case int integer when integer >= 0:
                return integer;
            case long integer when integer >= 0 && integer <= int.MaxValue:
                return (int)integer;
            case double number when number >= 0D && number <= int.MaxValue && Math.Truncate(number) == number:
                return (int)number;
            default:
                return null;
        }
    }

}
