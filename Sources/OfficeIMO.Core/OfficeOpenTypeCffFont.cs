using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Internal;

namespace OfficeIMO.Drawing;

/// <summary>First-party managed CFF1/CFF2 measurement and outline program.</summary>
internal sealed partial class OfficeOpenTypeCffFont : IOfficeCffBoundedFontProgram, IOfficeFontBaselineMetrics, IOfficeVariableFontProgram, IOfficeGlyphRunFontProgram, IOfficeMathFontProgram, IOfficeMathGlyphProgram {
    private readonly byte[] _data;
    private readonly OfficeOpenTypeReader _reader;
    private readonly OfficeCffFontData _cff;
    private readonly OfficeFontVariationModel _variations;
    private readonly OfficeOpenTypeHvarMetrics? _hvar;
    private readonly OfficeOpenTypeKerning _kerning;
    private readonly int _ascender;
    private readonly int _descender;
    private readonly int _lineGap;
    private readonly string _fingerprint;

    private OfficeOpenTypeCffFont(
        byte[] data,
        OfficeOpenTypeReader reader,
        OfficeCffFontData cff,
        OfficeFontVariationModel variations) {
        _data = (byte[])data.Clone();
        _reader = reader;
        _cff = cff;
        _variations = variations;
        _kerning = OfficeOpenTypeKerning.FromReader(reader, variations);
        _hvar = variations.IsVariable
            ? OfficeOpenTypeHvarMetrics.TryParse(reader, variations)
            : null;
        OfficeOpenTypeMvarMetrics? mvar = variations.IsVariable
            ? OfficeOpenTypeMvarMetrics.TryParse(reader, variations)
            : null;
        _ascender = checked(reader.Ascender + (mvar?.HorizontalAscenderDelta ?? 0));
        _descender = checked(reader.Descender + (mvar?.HorizontalDescenderDelta ?? 0));
        _lineGap = checked(reader.LineGap + (mvar?.HorizontalLineGapDelta ?? 0));
        _fingerprint = ComputeFingerprint(data, variations.Identity);
        MathConstants = !IsVariable && reader.TryGetTable("MATH", out int mathOffset, out int mathLength)
            ? OfficeOpenTypeMathConstants.TryRead(data, mathOffset, mathLength, reader.UnitsPerEm)
            : null;
        MathGlyphData = !IsVariable && reader.TryGetTable("MATH", out int glyphMathOffset, out int glyphMathLength)
            ? OfficeOpenTypeMathGlyphs.TryRead(data, glyphMathOffset, glyphMathLength, reader.GlyphCount) : null;
    }

    internal static OfficeOpenTypeCffFont? TryLoad(
        byte[] data,
        IReadOnlyDictionary<string, float>? variationValues,
        out string? error) {
        error = null;
        try {
            OfficeOpenTypeReader? reader = OfficeOpenTypeReader.TryCreate(data);
            if (reader == null || !reader.TryGetTable("CFF ", out _, out _) && !reader.TryGetTable("CFF2", out _, out _)) return null;
            OfficeFontVariationModel variations = OfficeFontVariationModel.Create(reader, variationValues);
            OfficeCffFontData cff = OfficeCffFontData.Parse(reader, variations);
            return new OfficeOpenTypeCffFont(data, reader, cff, variations);
        } catch (Exception exception) when (exception is InvalidDataException
                                            || exception is NotSupportedException
                                            || exception is ArgumentException
                                            || exception is OverflowException
                                            || exception is IndexOutOfRangeException) {
            error = exception.Message;
            return null;
        }
    }

    public string Fingerprint => _fingerprint;
    public OfficeMathFontConstants? MathConstants { get; }
    public OfficeMathGlyphData? MathGlyphData { get; }
    IReadOnlyDictionary<string, float> IOfficeVariableFontProgram.VariationCoordinatesForShaping =>
        _variations.DesignCoordinates;
    public string? DisplayName => _reader.ReadDisplayName();
    public int? CollectionIndex => null;
    public int UnitsPerEm => _reader.UnitsPerEm;
    public bool IsOpenTypeCff => true;
    public bool ProvidesComplexTextLayout => false;
    public double LineSpacingRatio => Math.Max(1, _ascender - _descender + _lineGap) / (double)_reader.UnitsPerEm;
    internal bool IsVariable => _variations.IsVariable || _cff.IsCff2;

    public byte[] GetFontDataForShaping() => (byte[])_data.Clone();

    public bool HasGlyphs(string text) {
        return _reader.HasGlyphs(text);
    }

    public double Measure(string text, double fontSize) {
        ValidateTextAndSize(text, fontSize);
        double scale = Scale(fontSize);
        long width = 0;
        var glyphs = new List<int>();
        var scalars = new List<int>();
        for (int index = 0; index < text.Length;) {
            int glyph = _reader.ReadMappedGlyph(text, ref index, out int scalar);
            if (glyph < 0) continue;
            glyphs.Add(glyph);
            scalars.Add(scalar);
        }
        bool[]? missingSpaces = FindMissingEmSpaces(glyphs, scalars);
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(glyphs, scalars, synthesizedSpaces: missingSpaces);
        for (int index = 0; index < glyphs.Count; index++) {
            width = checked(width + TextAdvanceWidth(glyphs[index], OfficeMissingSpaceMetrics.IsSynthesized(missingSpaces, index)) +
                positioning[index].XAdvance);
        }
        return width * scale;
    }

    public IReadOnlyList<double> MeasureTextElements(IReadOnlyList<string> elements, double fontSize) {
        ArgumentNullException.ThrowIfNull(elements);
        ValidateSize(fontSize);
        var result = new double[elements.Count];
        double scale = Scale(fontSize);
        var glyphs = new List<int>();
        var scalars = new List<int>();
        var elementIndexes = new List<int>();
        for (int elementIndex = 0; elementIndex < elements.Count; elementIndex++) {
            string text = elements[elementIndex];
            for (int textIndex = 0; textIndex < text.Length;) {
                int glyph = _reader.ReadMappedGlyph(text, ref textIndex, out int scalar);
                if (glyph < 0) continue;
                glyphs.Add(glyph);
                scalars.Add(scalar);
                elementIndexes.Add(elementIndex);
            }
        }
        bool[]? missingSpaces = FindMissingEmSpaces(glyphs, scalars);
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(glyphs, scalars, synthesizedSpaces: missingSpaces);
        for (int index = 0; index < glyphs.Count; index++) {
            result[elementIndexes[index]] += checked(
                TextAdvanceWidth(glyphs[index], OfficeMissingSpaceMetrics.IsSynthesized(missingSpaces, index)) +
                positioning[index].XAdvance) * scale;
        }
        return result;
    }

    public double LineHeight(double fontSize) {
        ValidateSize(fontSize);
        return Math.Max(1, _ascender - _descender) * Scale(fontSize);
    }

    public double BaselineOffset(double fontSize) {
        ValidateSize(fontSize);
        return _ascender * Scale(fontSize);
    }

    public IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContours(string text, double x, double y, double fontSize) =>
        GetTextContoursBounded(text, x, y, fontSize, int.MaxValue, CancellationToken.None);

    public IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContoursBounded(
        string text,
        double x,
        double y,
        double fontSize,
        int maximumPointCount,
        CancellationToken cancellationToken) => GetTextContoursBounded(
            text,
            x,
            y,
            fontSize,
            maximumPointCount,
            cancellationToken,
            new OfficeCffOperationBudget());

    public IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContoursBounded(
        string text,
        double x,
        double y,
        double fontSize,
        int maximumPointCount,
        CancellationToken cancellationToken,
        OfficeCffOperationBudget operationBudget) {
        ValidateTextAndSize(text, fontSize);
        ValidatePosition(x, y);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumPointCount);
        ArgumentNullException.ThrowIfNull(operationBudget);
        var contours = new List<List<OfficePoint>>();
        double scale = Scale(fontSize);
        double cursor = x;
        double baseline = EnsureFiniteGeometry(y + _ascender * scale);
        int pointCount = 0;
        var glyphs = new List<(int Glyph, int Scalar)>();
        for (int index = 0; index < text.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int glyph = _reader.ReadMappedGlyph(text, ref index, out int scalar);
            if (glyph < 0) continue;
            glyphs.Add((glyph, scalar));
        }

        var glyphIds = new List<int>(glyphs.Count);
        var scalars = new List<int>(glyphs.Count);
        foreach ((int glyph, int scalar) in glyphs) {
            glyphIds.Add(glyph);
            scalars.Add(scalar);
        }
        bool[]? missingSpaces = FindMissingEmSpaces(glyphIds, scalars);
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(glyphIds, scalars, synthesizedSpaces: missingSpaces);

        for (int index = 0; index < glyphs.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            int glyphId = glyphs[index].Glyph;
            double glyphX = EnsureFiniteGeometry(cursor + positioning[index].XPlacement * scale);
            if (!OfficeMissingSpaceMetrics.IsSynthesized(missingSpaces, index))
                RenderGlyph(glyphId, glyphX, baseline, scale, contours, ref pointCount, maximumPointCount, cancellationToken, operationBudget);
            int positionedAdvance = checked(
                TextAdvanceWidth(glyphId, OfficeMissingSpaceMetrics.IsSynthesized(missingSpaces, index)) +
                positioning[index].XAdvance);
            cursor = EnsureFiniteGeometry(cursor + positionedAdvance * scale);
        }
        return contours;
    }

    private bool[]? FindMissingEmSpaces(IReadOnlyList<int> glyphs, IReadOnlyList<int> scalars) {
        if (!OfficeMissingSpaceMetrics.ContainsUnmappedEmSpace(glyphs, scalars)) return null;
        return OfficeMissingSpaceMetrics.FindMissingEmSpaces(glyphs, scalars, scalar => _reader.MapGlyph(scalar) != 0);
    }

    private int TextAdvanceWidth(int glyph, bool synthesizedSpace) =>
        synthesizedSpace ? _reader.UnitsPerEm : AdvanceWidth(glyph);

    public bool TryGetGlyphMetrics(int scalar, out int glyphId, out int advanceWidth) {
        glyphId = _reader.MapGlyph(scalar);
        advanceWidth = glyphId == 0 ? 0 : AdvanceWidth(glyphId);
        return glyphId != 0;
    }

    internal int GetKerningAdjustment(int leftGlyphId, int rightGlyphId, int leftScalar, int rightScalar) {
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(
            new[] { leftGlyphId, rightGlyphId },
            new[] { leftScalar, rightScalar });
        return positioning.Length > 0 ? positioning[0].XAdvance : 0;
    }

    internal OfficeOpenTypeGlyphPositioning[] PositionGlyphRun(
        IReadOnlyList<int> glyphs,
        IReadOnlyList<int> scalars,
        System.Threading.CancellationToken cancellationToken = default) => _kerning.PositionRun(glyphs, scalars, cancellationToken);

    /// <summary>Positions logical substituted tokens before bidi reordering, declining unsupported active GPOS.</summary>
    internal bool TryPositionGlyphRun(IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> logicalTokens,
        string? language, System.Threading.CancellationToken cancellationToken,
        out OfficeOpenTypeGlyphPositioning[] positions, bool rejectMarkAdjustments = false,
        OfficeOpenTypePositioningOptions? options = null) =>
        _kerning.TryPositionRun(logicalTokens, language, cancellationToken, out positions, rejectMarkAdjustments, options);

    public double MeasureShapedText(string text, OfficeTextShapingResult result, double fontSize) {
        long advance = GetShapedTextAdvance(text, result);
        ValidateSize(fontSize);
        return Math.Abs(advance * Scale(fontSize));
    }

    // Retain the same signed measure when qualifying a logical slice for independent painting.
    internal long GetShapedTextAdvance(string text, OfficeTextShapingResult result) {
        PositionedGlyph[] glyphs = ValidateShapedGlyphs(text, result);
        long advance = 0;
        for (int index = 0; index < glyphs.Length; index++) {
            advance = checked(advance + (result.Direction == OfficeTextDirection.TopToBottom
                ? glyphs[index].AdvanceHeight
                : glyphs[index].AdvanceWidth));
        }
        return advance;
    }

    bool IOfficeGlyphRunFontProgram.TryPlaceGlyphs(string text, OfficeTextShapingResult? result, double fontSize,
        CancellationToken cancellationToken, out OfficePlacedGlyph[] glyphs) {
        glyphs = Array.Empty<OfficePlacedGlyph>();
        if (string.IsNullOrEmpty(text)) return false;
        double scale = Scale(fontSize);
        if (result != null) {
            if (result.Direction == OfficeTextDirection.TopToBottom || GetShapedTextAdvance(text, result) < 0L) return false;
            PositionedGlyph[] shaped = ValidateShapedGlyphs(text, result);
            glyphs = new OfficePlacedGlyph[shaped.Length];
            for (int index = 0; index < shaped.Length; index++) {
                PositionedGlyph glyph = shaped[index];
                OfficeShapedGlyph source = result.Glyphs[index];
                glyphs[index] = new OfficePlacedGlyph(glyph.GlyphId, glyph.AdvanceWidth * scale, glyph.OffsetX * scale,
                    glyph.OffsetY * scale, source.UnicodeText, source.TextIndex, result.GetLogicalClusterStart(index));
            }
            return true;
        }

        var glyphIds = new List<int>(text.Length);
        var scalars = new List<int>(text.Length);
        var textIndexes = new List<int>(text.Length);
        for (int index = 0; index < text.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int textIndex = index;
            int glyph = _reader.ReadMappedGlyph(text, ref index, out int scalar);
            if (glyph < 0) continue;
            if (glyph == 0) return false;
            glyphIds.Add(glyph);
            scalars.Add(scalar);
            textIndexes.Add(textIndex);
        }
        if (glyphIds.Count == 0) return false;
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(glyphIds, scalars);
        glyphs = OfficePlacedGlyph.FromScalars(text, glyphIds, textIndexes,
            index => checked(AdvanceWidth(glyphIds[index]) + positioning[index].XAdvance) * scale,
            index => positioning[index].XPlacement * scale);
        return true;
    }

    bool IOfficeGlyphRunFontProgram.TryGetGlyphContours(int glyphId, double fontSize, CancellationToken cancellationToken,
        out List<List<OfficePoint>> contours) {
        contours = new List<List<OfficePoint>>();
        int pointCount = 0;
        RenderGlyph(glyphId, 0D, 0D, Scale(fontSize), contours, ref pointCount, OfficePlacedGlyph.MaximumOutlinePoints,
            cancellationToken, new OfficeCffOperationBudget());
        return contours.Count > 0;
    }

    public IReadOnlyList<IReadOnlyList<OfficePoint>> GetShapedTextContours(
        string text,
        OfficeTextShapingResult result,
        double x,
        double y,
        double fontSize) => GetShapedTextContoursBounded(
            text,
            result,
            x,
            y,
            fontSize,
            int.MaxValue,
            CancellationToken.None);

    public IReadOnlyList<IReadOnlyList<OfficePoint>> GetShapedTextContoursBounded(
        string text,
        OfficeTextShapingResult result,
        double x,
        double y,
        double fontSize,
        int maximumPointCount,
        CancellationToken cancellationToken) => GetShapedTextContoursBounded(
            text,
            result,
            x,
            y,
            fontSize,
            maximumPointCount,
            cancellationToken,
            new OfficeCffOperationBudget());

    public IReadOnlyList<IReadOnlyList<OfficePoint>> GetShapedTextContoursBounded(
        string text,
        OfficeTextShapingResult result,
        double x,
        double y,
        double fontSize,
        int maximumPointCount,
        CancellationToken cancellationToken,
        OfficeCffOperationBudget operationBudget) {
        PositionedGlyph[] glyphs = ValidateShapedGlyphs(text, result);
        ValidateSize(fontSize);
        ValidatePosition(x, y);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumPointCount);
        ArgumentNullException.ThrowIfNull(operationBudget);
        var contours = new List<List<OfficePoint>>();
        double scale = Scale(fontSize);
        if (result.Direction == OfficeTextDirection.TopToBottom) {
            double cursorY = y;
            int verticalPointCount = 0;
            for (int index = 0; index < glyphs.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                PositionedGlyph glyph = glyphs[index];
                RenderGlyph(
                    glyph.GlyphId,
                    EnsureFiniteGeometry(x + glyph.OffsetX * scale),
                    EnsureFiniteGeometry(cursorY - glyph.OffsetY * scale),
                    scale,
                    contours,
                    ref verticalPointCount,
                    maximumPointCount,
                    cancellationToken,
                    operationBudget);
                cursorY = EnsureFiniteGeometry(cursorY - glyph.AdvanceHeight * scale);
            }
            return contours;
        }
        long totalAdvance = 0;
        for (int index = 0; index < glyphs.Length; index++) totalAdvance = checked(totalAdvance + glyphs[index].AdvanceWidth);
        bool negativeDirection = totalAdvance < 0;
        double cursor = negativeDirection ? EnsureFiniteGeometry(x - (totalAdvance * scale)) : x;
        double baseline = EnsureFiniteGeometry(y + _ascender * scale);
        int pointCount = 0;
        for (int index = 0; index < glyphs.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PositionedGlyph glyph = glyphs[index];
            if (negativeDirection) cursor = EnsureFiniteGeometry(cursor + glyph.AdvanceWidth * scale);
            RenderGlyph(
                glyph.GlyphId,
                EnsureFiniteGeometry(cursor + glyph.OffsetX * scale),
                EnsureFiniteGeometry(baseline - glyph.OffsetY * scale),
                scale,
                contours,
                ref pointCount,
                maximumPointCount,
                cancellationToken,
                operationBudget);
            if (!negativeDirection) cursor = EnsureFiniteGeometry(cursor + glyph.AdvanceWidth * scale);
        }
        return contours;
    }

    private void RenderGlyph(
        int glyphId,
        double x,
        double baseline,
        double scale,
        List<List<OfficePoint>> contours,
        ref int pointCount,
        int maximumPointCount,
        CancellationToken cancellationToken,
        OfficeCffOperationBudget operationBudget) {
        if (glyphId < 0 || glyphId >= _cff.GlyphCount) throw new InvalidDataException("A CFF glyph identifier is outside CharStrings.");
        var sink = new CffPathSink(x, baseline, scale, contours, pointCount, maximumPointCount, cancellationToken);
        OfficeCffGlyphPath? path = GetCachedGlyphPath(glyphId);
        bool replayed = path != null && operationBudget.TryConsume(path.Operations);
        if (replayed) {
            try {
                path!.Replay(sink);
            } catch (Exception exception) when (exception is not OperationCanceledException) {
                // The program stops at the same point and charges only the operations it reached.
                operationBudget.Refund(path!.Operations);
                sink = new CffPathSink(x, baseline, scale, contours, pointCount, maximumPointCount, cancellationToken);
                replayed = false;
            }
        }
        if (!replayed) {
            int remaining = operationBudget.RemainingOperations;
            uint randomState = operationBudget.RandomState;
            OfficeCffFontData.CffSlice charString = _cff.GetCharString(glyphId);
            var recorder = new OfficeCffGlyphPath.Recorder(sink, charString.Length);
            bool complete = true;
            try {
                new OfficeType2CharStringInterpreter(_cff, glyphId, recorder, cancellationToken, operationBudget).Render(charString);
            } catch (Exception exception) when ((exception is InvalidDataException or NotSupportedException or OverflowException) &&
                !sink.Failed && operationBudget.RemainingOperations > 0) {
                // One damaged glyph program ends its own outline; the text around it still draws.
                sink.CloseContour();
                complete = false;
            }
            // A program that draws random numbers can produce another outline next time.
            if (complete && path == null && operationBudget.RandomState == randomState)
                CacheGlyphPath(glyphId, recorder.ToPath(remaining - operationBudget.RemainingOperations));
        }
        pointCount = sink.PointCount;
    }

    private const int MaximumCachedGlyphPaths = 4096;
    // At most about 2 MB of path data per font; glyphs beyond it run their program on each use.
    private const int MaximumCachedGlyphPathSize = 1 << 18;
    private readonly object _glyphPathSync = new();
    private Dictionary<int, OfficeCffGlyphPath>? _glyphPaths;
    private int _cachedGlyphPathSize;

    private OfficeCffGlyphPath? GetCachedGlyphPath(int glyphId) {
        lock (_glyphPathSync) {
            return _glyphPaths != null && _glyphPaths.TryGetValue(glyphId, out OfficeCffGlyphPath? path) ? path : null;
        }
    }

    private void CacheGlyphPath(int glyphId, OfficeCffGlyphPath path) {
        lock (_glyphPathSync) {
            _glyphPaths ??= new Dictionary<int, OfficeCffGlyphPath>();
            if (_glyphPaths.Count >= MaximumCachedGlyphPaths ||
                path.Size > MaximumCachedGlyphPathSize - _cachedGlyphPathSize ||
                _glyphPaths.ContainsKey(glyphId)) return;
            _glyphPaths.Add(glyphId, path);
            _cachedGlyphPathSize += path.Size;
        }
    }

    private PositionedGlyph[] ValidateShapedGlyphs(string text, OfficeTextShapingResult result) {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(result);
        if (text.Length > 0 && result.Glyphs.Count == 0) throw new ArgumentException("Drawing text shaping provider returned no glyphs for non-empty text.", nameof(result));
        var glyphs = new PositionedGlyph[result.Glyphs.Count];
        for (int index = 0; index < result.Glyphs.Count; index++) {
            OfficeShapedGlyph glyph = result.Glyphs[index];
            if (glyph.GlyphId <= 0 || glyph.GlyphId >= _reader.GlyphCount) {
                throw new ArgumentException("Drawing text shaping provider returned a glyph outside the selected font range.", nameof(result));
            }
            if (glyph.TextIndex < 0 || glyph.TextIndex > text.Length || glyph.UnicodeText.Length > text.Length - glyph.TextIndex
                || !string.Equals(text.Substring(glyph.TextIndex, glyph.UnicodeText.Length), glyph.UnicodeText, StringComparison.Ordinal)) {
                throw new ArgumentException("Drawing text shaping provider returned a Unicode mapping outside the source text.", nameof(result));
            }
            glyphs[index] = new PositionedGlyph(
                glyph.GlyphId,
                checked((glyph.AdvanceWidth ?? AdvanceWidth(glyph.GlyphId)) + result.GetAdvanceAdjustment(index)),
                glyph.AdvanceHeight ?? 0,
                glyph.OffsetX,
                glyph.OffsetY);
        }
        return glyphs;
    }

    private double Scale(double fontSize) => fontSize / _reader.UnitsPerEm;

    private int AdvanceWidth(int glyphId) => checked(
        _reader.AdvanceWidth(glyphId) + (_hvar?.AdvanceWidthDelta(glyphId) ?? 0));

    private static void ValidateTextAndSize(string text, double fontSize) {
        ArgumentNullException.ThrowIfNull(text);
        ValidateSize(fontSize);
    }

    private static void ValidateSize(double fontSize) {
        if (fontSize <= 0D || double.IsNaN(fontSize) || double.IsInfinity(fontSize)) throw new ArgumentOutOfRangeException(nameof(fontSize));
    }

    private static void ValidatePosition(double x, double y) {
        if (double.IsNaN(x) || double.IsInfinity(x)) throw new ArgumentOutOfRangeException(nameof(x));
        if (double.IsNaN(y) || double.IsInfinity(y)) throw new ArgumentOutOfRangeException(nameof(y));
    }

    private static double EnsureFiniteGeometry(double value) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException("fontSize", "CFF outline positioning produced non-finite geometry.");
        }
        return value;
    }

    private static int ReadScalar(string text, ref int index) {
        char first = text[index++];
        return char.IsHighSurrogate(first) && index < text.Length && char.IsLowSurrogate(text[index])
            ? char.ConvertToUtf32(first, text[index++])
            : first;
    }

    private static string ComputeFingerprint(byte[] data, string variationIdentity) {
        using HashAlgorithm hash = SHA256.Create();
        byte[] identity = Encoding.UTF8.GetBytes("OfficeIMO.CFF.FontProgram.v1\n" + variationIdentity);
        hash.TransformBlock(identity, 0, identity.Length, identity, 0);
        // The final call returns a copy of its input, which here would be the whole font.
        hash.TransformBlock(data, 0, data.Length, data, 0);
        hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
        return "sha256:" + OfficeRuntimeCompatibility.ToLowerHexString(hash.Hash!);
    }

    private readonly struct PositionedGlyph {
        internal PositionedGlyph(int glyphId, int advanceWidth, int advanceHeight, int offsetX, int offsetY) {
            GlyphId = glyphId;
            AdvanceWidth = advanceWidth;
            AdvanceHeight = advanceHeight;
            OffsetX = offsetX;
            OffsetY = offsetY;
        }

        internal int GlyphId { get; }
        internal int AdvanceWidth { get; }
        internal int AdvanceHeight { get; }
        internal int OffsetX { get; }
        internal int OffsetY { get; }
    }

    private sealed class CffPathSink : IOfficeCffPathSink {
        private const double CurveTolerance = 0.05D;
        private const int MaximumCurveDepth = 12;
        private const int ExpectedContourPoints = 32;
        private readonly double _originX;
        private readonly double _baseline;
        private readonly double _scale;
        private readonly List<List<OfficePoint>> _contours;
        private readonly int _maximumPointCount;
        private readonly CancellationToken _cancellationToken;
        private List<OfficePoint>? _current;
        private OfficePoint _currentPoint;

        internal CffPathSink(
            double originX,
            double baseline,
            double scale,
            List<List<OfficePoint>> contours,
            int existingPointCount,
            int maximumPointCount,
            CancellationToken cancellationToken) {
            _originX = originX;
            _baseline = baseline;
            _scale = scale;
            _contours = contours;
            PointCount = existingPointCount;
            _maximumPointCount = maximumPointCount;
            _cancellationToken = cancellationToken;
        }

        internal int PointCount { get; private set; }

        /// <summary>The position or size the caller asked for cannot be represented, which no glyph program causes.</summary>
        internal bool Failed { get; private set; }

        public void MoveTo(double x, double y) {
            CloseContour();
            _current = OfficeContourPool.Rent(ExpectedContourPoints);
            Add(Transform(x, y));
        }

        public void LineTo(double x, double y) => Add(Transform(x, y));

        public void CurveTo(double control1X, double control1Y, double control2X, double control2Y, double x, double y) {
            EnsureCurrent();
            FlattenCubic(
                _currentPoint,
                Transform(control1X, control1Y),
                Transform(control2X, control2Y),
                Transform(x, y),
                0);
        }

        public void CloseContour() {
            if (_current == null) return;
            if (_current.Count >= 3) {
                OfficePoint first = _current[0];
                if (_current[_current.Count - 1] != first) Add(first);
                _contours.Add(_current);
            } else {
                OfficeContourPool.Release(_current);
            }
            _current = null;
        }

        private OfficePoint Transform(double x, double y) {
            var point = new OfficePoint(_originX + x * _scale, _baseline - y * _scale);
            EnsureFinitePoint(point);
            return point;
        }

        [System.Runtime.CompilerServices.MethodImpl(OfficeHotLoop.Optimized)]
        private void FlattenCubic(OfficePoint start, OfficePoint control1, OfficePoint control2, OfficePoint end, int depth) {
            double chordX = end.X - start.X, chordY = end.Y - start.Y;
            double chord = Math.Sqrt((chordX * chordX) + (chordY * chordY));
            double flatness = Math.Max(DistanceToLine(control1, start, end, chord), DistanceToLine(control2, start, end, chord));
            if (depth >= MaximumCurveDepth || flatness <= CurveTolerance) {
                Add(end);
                return;
            }
            OfficePoint startControl = Mid(start, control1);
            OfficePoint controls = Mid(control1, control2);
            OfficePoint controlEnd = Mid(control2, end);
            OfficePoint leftControl = Mid(startControl, controls);
            OfficePoint rightControl = Mid(controls, controlEnd);
            OfficePoint midpoint = Mid(leftControl, rightControl);
            FlattenCubic(start, startControl, leftControl, midpoint, depth + 1);
            FlattenCubic(midpoint, rightControl, controlEnd, end, depth + 1);
        }

        private void Add(OfficePoint point) {
            _cancellationToken.ThrowIfCancellationRequested();
            EnsureFinitePoint(point);
            if (PointCount >= _maximumPointCount) throw OfficeFontOutlineLimit.Exceeded(_maximumPointCount);
            EnsureCurrent();
            _current!.Add(point);
            _currentPoint = point;
            PointCount++;
        }

        private void EnsureCurrent() {
            _current ??= OfficeContourPool.Rent(ExpectedContourPoints);
        }

        // Halving first keeps the midpoint of two finite points finite.
        private static OfficePoint Mid(OfficePoint left, OfficePoint right) =>
            new OfficePoint((left.X / 2D) + (right.X / 2D), (left.Y / 2D) + (right.Y / 2D));

        private void EnsureFinitePoint(OfficePoint point) {
            if (double.IsNaN(point.X) || double.IsInfinity(point.X) ||
                double.IsNaN(point.Y) || double.IsInfinity(point.Y)) {
                Failed = true;
                throw new InvalidDataException("A transformed CFF path coordinate is not finite.");
            }
        }

        private static double DistanceToLine(OfficePoint point, OfficePoint start, OfficePoint end, double length) {
            if (length <= double.Epsilon) {
                double dx = point.X - start.X;
                double dy = point.Y - start.Y;
                return Math.Sqrt((dx * dx) + (dy * dy));
            }
            return Math.Abs(((end.Y - start.Y) * point.X) - ((end.X - start.X) * point.Y) + (end.X * start.Y) - (end.Y * start.X)) / length;
        }
    }
}
