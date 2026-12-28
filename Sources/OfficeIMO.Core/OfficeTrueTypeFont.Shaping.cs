using System.Runtime.CompilerServices;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeTrueTypeFont {
    private byte[]? _fontDataForShaping;
    private ConditionalWeakTable<OfficeTextShapingResult, PreparedStaticRun>? _shortShapedRuns;

    private sealed record PreparedStaticRun(string Source, ShapedTextRun Run);

    internal byte[] FontDataForShaping {
        get {
            byte[]? existing = _fontDataForShaping;
            if (existing != null) return existing;
            var snapshot = (byte[])_data.Clone();
            return System.Threading.Interlocked.CompareExchange(
                ref _fontDataForShaping,
                snapshot,
                null) ?? snapshot;
        }
    }

    internal int UnitsPerEm => _unitsPerEm;

    int IOfficeFontProgram.UnitsPerEm => UnitsPerEm;

    internal bool TryGetGlyphMetrics(int scalar, out int glyphId, out int advanceWidth) {
        ushort mapped = MapGlyph(scalar);
        glyphId = mapped;
        advanceWidth = mapped == 0 ? 0 : AdvanceWidth(mapped);
        return mapped != 0;
    }

    internal int GetKerningAdjustment(
        int leftGlyphId,
        int rightGlyphId,
        int leftScalar,
        int rightScalar) {
        if ((uint)leftGlyphId > ushort.MaxValue || (uint)rightGlyphId > ushort.MaxValue) return 0;
        return Kerning((ushort)leftGlyphId, (ushort)rightGlyphId, leftScalar, rightScalar);
    }

    internal OfficeOpenTypeGlyphPositioning[] PositionGlyphRun(
        IReadOnlyList<int> glyphs,
        IReadOnlyList<int> scalars,
        System.Threading.CancellationToken cancellationToken = default) => _kerning.PositionRun(glyphs, scalars, cancellationToken);

    /// <summary>The adjustment <see cref="PositionGlyphRun"/> gives a pair, when it depends on no other pair of the run.</summary>
    internal bool TryGetIndependentPairAdvance(int leftGlyphId, int rightGlyphId, int leftScalar, int rightScalar, out int advance) =>
        _kerning.TryGetIndependentPairAdvance((ushort)leftGlyphId, (ushort)rightGlyphId, leftScalar, rightScalar, out advance);

    /// <summary>Positions logical substituted tokens before bidi reordering, declining unsupported active GPOS.</summary>
    internal bool TryPositionGlyphRun(IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> logicalTokens,
        string? language, System.Threading.CancellationToken cancellationToken,
        out OfficeOpenTypeGlyphPositioning[] positions, bool rejectMarkAdjustments = false,
        OfficeOpenTypePositioningOptions? options = null) =>
        _kerning.TryPositionRun(logicalTokens, language, cancellationToken, out positions, rejectMarkAdjustments, options);

    /// <summary>Positions an already validated BMP scalar run using the same pair adjustment and tracking owner as native paint.</summary>
    internal IReadOnlyList<double> PositionPortableScalars(string text, double fontSize) {
        var glyphs = new List<int>(text.Length);
        var scalars = new List<int>(text.Length);
        var indexes = new List<int>(text.Length);
        for (int i = 0; i < text.Length; i++) { glyphs.Add(MapGlyph(text[i])); scalars.Add(text[i]); indexes.Add(i); }
        OfficeOpenTypeGlyphPositioning[] positioned = PositionGlyphRun(glyphs, scalars);
        bool[]? boundaries = TrackingBoundaries(text, indexes);
        double scale = ScaleFor(fontSize), tracking = HorizontalTracking(fontSize), cursor = 0;
        var positions = new double[text.Length];
        for (int i = 0; i < positions.Length; i++) {
            positions[i] = cursor + positioned[i].XPlacement * scale;
            cursor += (AdvanceWidth((ushort)glyphs[i]) + positioned[i].XAdvance) * scale +
                (boundaries == null || boundaries[i] ? tracking : 0);
        }
        return positions;
    }

    bool IOfficeColorFontProgram.HasColorGlyph(int glyphId) => _colorGlyphs?.HasColorGlyph(glyphId) == true;

    bool IOfficeColorFontProgram.IsColorGlyphApproximated(int glyphId, CancellationToken cancellationToken) {
        if (_colorGlyphs == null) return false;
        // A gradient beyond the drawing limits shows only when the glyph is drawn.
        if (_colorGlyphs.HasPaintGraph(glyphId)) TryGetBitmapGlyph(glyphId, null, OfficeColor.Black, out _, cancellationToken);
        return _colorGlyphs.IsApproximated(glyphId);
    }

    bool IOfficeColorFontProgram.TryGetColorLayers(
        int glyphId,
        string? palette,
        OfficeColor foreground,
        out IReadOnlyList<OfficeColorGlyphLayer> layers) {
        if (_colorGlyphs != null) return _colorGlyphs.TryGetLayers(glyphId, palette, foreground, out layers);
        layers = Array.Empty<OfficeColorGlyphLayer>();
        return false;
    }

    byte[] IOfficeFontProgram.GetFontDataForShaping() => (byte[])FontDataForShaping.Clone();

    bool IOfficeFontProgram.HasGlyphs(string text) => HasGlyphs(text);

    IReadOnlyList<double> IOfficeFontProgram.MeasureTextElements(
        IReadOnlyList<string> elements,
        double fontSize) => MeasureTextElements(elements, fontSize);

    double IOfficeFontProgram.LineSpacingRatio => LineSpacingRatio;

    bool IOfficeFontProgram.TryGetGlyphMetrics(
        int scalar,
        out int glyphId,
        out int advanceWidth) => TryGetGlyphMetrics(scalar, out glyphId, out advanceWidth);

    /// <inheritdoc />
    public bool IsOpenTypeCff => false;

    /// <inheritdoc />
    public bool ProvidesComplexTextLayout => false;

    double IOfficeFontProgram.MeasureShapedText(
        string text,
        OfficeTextShapingResult result,
        double fontSize) {
        OfficeTrueTypeVariations.WorkBudget? workBudget = _variations?.CreateWorkBudget();
        return CreateShapedTextRun(text, result, workBudget, CancellationToken.None).Measure(fontSize);
    }

    IReadOnlyList<IReadOnlyList<OfficePoint>> IOfficeFontProgram.GetShapedTextContours(
        string text,
        OfficeTextShapingResult result,
        double x,
        double y,
        double fontSize) {
        OfficeTrueTypeVariations.WorkBudget? workBudget = _variations?.CreateWorkBudget();
        return CreateShapedTextRun(text, result, workBudget, CancellationToken.None).GetContours(
            x,
            y,
            fontSize,
            variationWorkBudget: workBudget);
    }

    IReadOnlyList<IReadOnlyList<OfficePoint>> IOfficeBoundedFontProgram.GetShapedTextContoursBounded(
        string text,
        OfficeTextShapingResult result,
        double x,
        double y,
        double fontSize,
        int maximumPointCount,
        CancellationToken cancellationToken) {
        OfficeTrueTypeVariations.WorkBudget? workBudget = _variations?.CreateWorkBudget();
        return CreateShapedTextRun(text, result, workBudget, cancellationToken).GetContours(
            x,
            y,
            fontSize,
            maximumPointCount,
            cancellationToken,
            workBudget);
    }

    internal ShapedTextRun CreateShapedTextRun(
        string text,
        OfficeTextShapingResult result,
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(result);
        if (text.Length > 0 && result.Glyphs.Count == 0) {
            throw new ArgumentException(
                "Drawing text shaping provider returned no glyphs for non-empty text.",
                nameof(result));
        }
        if (_variations == null && _tracking == null && text.Length <= 128 && result.Glyphs.Count <= 192) {
            // Measurement and painting can share validation for the same immutable
            // result on this font. Cache entries live only while their results are retained.
            cancellationToken.ThrowIfCancellationRequested();
            var cache = Volatile.Read(ref _shortShapedRuns);
            if (cache == null) {
                var created = new ConditionalWeakTable<OfficeTextShapingResult, PreparedStaticRun>();
                cache = Interlocked.CompareExchange(ref _shortShapedRuns, created, null) ?? created;
            }
            if (!cache.TryGetValue(result, out PreparedStaticRun? prepared)) {
                prepared = cache.GetValue(result, key => new PreparedStaticRun(text,
                    BuildShapedTextRun(text, key, variationWorkBudget, cancellationToken)));
            }
            if (string.Equals(prepared.Source, text, StringComparison.Ordinal)) return prepared.Run;
        }
        return BuildShapedTextRun(text, result, variationWorkBudget, cancellationToken);
    }

    private ShapedTextRun BuildShapedTextRun(string text, OfficeTextShapingResult result,
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget, CancellationToken cancellationToken) {
        variationWorkBudget ??= _variations?.CreateWorkBudget();

        var glyphs = new PositionedGlyph[result.Glyphs.Count];
        var indexes = new int[result.Glyphs.Count];
        long totalAdvance = 0;
        for (int index = 0; index < result.Glyphs.Count; index++) {
            OfficeShapedGlyph glyph = result.Glyphs[index];
            if (glyph.GlyphId <= 0 || glyph.GlyphId >= _numGlyphs) {
                throw new ArgumentException(
                    "Drawing text shaping provider returned glyph id " +
                    glyph.GlyphId.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                    ", which is outside the selected font glyph range.",
                    nameof(result));
            }
            if (glyph.TextIndex < 0 ||
                glyph.TextIndex > text.Length ||
                glyph.UnicodeText.Length > text.Length - glyph.TextIndex ||
                string.CompareOrdinal(text, glyph.TextIndex, glyph.UnicodeText, 0, glyph.UnicodeText.Length) != 0) {
                throw new ArgumentException(
                    "Drawing text shaping provider returned a Unicode mapping outside the source text.",
                    nameof(result));
            }

            indexes[index] = glyph.TextIndex;
            glyphs[index] = new PositionedGlyph(
                (ushort)glyph.GlyphId,
                checked(
                    (glyph.AdvanceWidth ?? AdvanceWidth(
                        (ushort)glyph.GlyphId,
                        variationWorkBudget,
                        cancellationToken)) +
                    result.GetAdvanceAdjustment(index)),
                glyph.AdvanceHeight ?? 0,
                glyph.OffsetX,
                glyph.OffsetY);
            totalAdvance += glyphs[index].AdvanceWidth;
        }
        bool[]? boundaries = TrackingBoundaries(text, indexes, totalAdvance < 0);
        if (boundaries != null) {
            for (int index = 0; index < glyphs.Length; index++) glyphs[index].TrackingBoundary = boundaries[index];
        }

        return new ShapedTextRun(this, glyphs, result.Direction);
    }

    internal sealed partial class ShapedTextRun {
        private readonly OfficeTrueTypeFont _font;
        internal readonly PositionedGlyph[] _glyphs;
        private readonly long _advanceWidth;
        private readonly long _advanceHeight;
        private readonly int _trackingGlyphCount;

        internal ShapedTextRun(OfficeTrueTypeFont font, PositionedGlyph[] glyphs, OfficeTextDirection direction) {
            _font = font;
            _glyphs = glyphs;
            Direction = direction;
            long width = 0L;
            long height = 0L;
            for (int index = 0; index < glyphs.Length; index++) {
                width = checked(width + glyphs[index].AdvanceWidth);
                height = checked(height + glyphs[index].AdvanceHeight);
                if (glyphs[index].TrackingBoundary) _trackingGlyphCount++;
            }
            _advanceWidth = width;
            _advanceHeight = height;
        }

        private ShapedTextRun(OfficeTrueTypeFont font, ShapedTextRun source) {
            _font = font;
            _glyphs = source._glyphs;
            Direction = source.Direction;
            _advanceWidth = source._advanceWidth;
            _advanceHeight = source._advanceHeight;
            _trackingGlyphCount = source._trackingGlyphCount;
        }

        // Output-scale tracking changes its evaluation size, not the retained glyph positions.
        internal ShapedTextRun WithMetricFont(OfficeTrueTypeFont font) =>
            ReferenceEquals(font, _font) ? this : new ShapedTextRun(font, this);

        internal bool HasNegativeAdvance => _advanceWidth < 0L;
        internal bool HasZeroTrackedAdvance => _advanceWidth == 0L && _font._tracking != null && _trackingGlyphCount != 0;
        internal OfficeTextDirection Direction { get; }

        internal double Measure(double fontSize) => Direction == OfficeTextDirection.TopToBottom
            ? Math.Abs(_advanceHeight * _font.ScaleFor(fontSize))
            : Math.Abs(_advanceWidth * _font.ScaleFor(fontSize) + SignedTracking(fontSize) * _trackingGlyphCount);

        private double SignedTracking(double fontSize) =>
            (_advanceWidth < 0L ? -1D : 1D) * _font.HorizontalTracking(fontSize);

        internal List<List<OfficePoint>> GetContours(
            double x,
            double y,
            double fontSize,
            int maximumPointCount = int.MaxValue,
            CancellationToken cancellationToken = default,
            OfficeTrueTypeVariations.WorkBudget? variationWorkBudget = null) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumPointCount);
            var contours = new List<List<OfficePoint>>();
            double scale = _font.ScaleFor(fontSize);
            if (Direction == OfficeTextDirection.TopToBottom) {
                double cursorY = y;
                int verticalPointCount = 0;
                variationWorkBudget ??= _font._variations?.CreateWorkBudget();
                for (int index = 0; index < _glyphs.Length; index++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    PositionedGlyph glyph = _glyphs[index];
                    double glyphX = x + (glyph.OffsetX * scale);
                    double glyphBaseline = cursorY - (glyph.OffsetY * scale);
                    _font.AppendGlyphContours(contours, glyph.GlyphId, new FontTransform(scale, 0D, 0D, -scale, glyphX, glyphBaseline),
                        variationWorkBudget, maximumPointCount, ref verticalPointCount, cancellationToken);
                    cursorY -= glyph.AdvanceHeight * scale;
                }
                return contours;
            }
            bool negativeDirection = _advanceWidth < 0L;
            double tracking = SignedTracking(fontSize);
            double cursor = negativeDirection ? x - (_advanceWidth * scale + tracking * _trackingGlyphCount) : x;
            double baseline = y + (_font._ascender * scale);
            int pointCount = 0;
            variationWorkBudget ??= _font._variations?.CreateWorkBudget();
            for (int index = 0; index < _glyphs.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                PositionedGlyph glyph = _glyphs[index];
                if (negativeDirection) {
                    cursor += glyph.AdvanceWidth * scale + (glyph.TrackingBoundary ? tracking : 0D);
                }
                double glyphX = cursor + (glyph.OffsetX * scale);
                double glyphBaseline = baseline - (glyph.OffsetY * scale);
                _font.AppendGlyphContours(contours, glyph.GlyphId, new FontTransform(scale, 0D, 0D, -scale, glyphX, glyphBaseline),
                    variationWorkBudget, maximumPointCount, ref pointCount, cancellationToken);
                if (!negativeDirection) {
                    cursor += glyph.AdvanceWidth * scale + (glyph.TrackingBoundary ? tracking : 0D);
                }
            }
            return contours;
        }
    }

    internal struct PositionedGlyph {
        internal PositionedGlyph(ushort glyphId, int advanceWidth, int advanceHeight, int offsetX, int offsetY) {
            TrackingBoundary = true;
            GlyphId = glyphId;
            AdvanceWidth = advanceWidth;
            AdvanceHeight = advanceHeight;
            OffsetX = offsetX;
            OffsetY = offsetY;
        }

        internal bool TrackingBoundary { get; set; }
        internal ushort GlyphId { get; }
        internal int AdvanceWidth { get; }
        internal int AdvanceHeight { get; }
        internal int OffsetX { get; }
        internal int OffsetY { get; }
    }
}
