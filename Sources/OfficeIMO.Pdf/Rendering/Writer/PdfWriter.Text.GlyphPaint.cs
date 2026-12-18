using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Retains the writer's exact arithmetic order for one encoded glyph's native placement.</summary>
    private readonly record struct GlyphPaintPlacement(double X, double Baseline, double OffsetX, double OffsetY,
        double HorizontalScale, double Shear, bool SyntheticBold) {
        internal OfficePoint TransformPoint(OfficePoint point) =>
            new(X + (OffsetX + point.X - point.Y * Shear) * HorizontalScale, Baseline + OffsetY - point.Y);
    }

    /// <summary>Encloses selected glyph paint in PDF coordinates; whitespace has no painted bounds.</summary>
    private static (double Left, double Bottom, double Right, double Top)? GetGlyphPaintBounds(
        RichSeg segment, string text, double x, double baseline, PdfCreateOptions options,
        Dictionary<byte[], IOfficeBoundedFontProgram> fontCache, PdfCreateOptions? encodingOptions = null,
        PdfTextShowCommand? paintCommand = null, CancellationToken cancellationToken = default) {
        double left = double.PositiveInfinity, bottom = double.PositiveInfinity;
        double right = double.NegativeInfinity, top = double.NegativeInfinity;
        foreach (var glyph in EnumerateGlyphPaintContours(segment, text, x, baseline, options, fontCache,
            encodingOptions, paintCommand, cancellationToken: cancellationToken)) {
            foreach (var contour in glyph.Contours) foreach (OfficePoint point in contour) {
                left = Math.Min(left, point.X); bottom = Math.Min(bottom, point.Y);
                right = Math.Max(right, point.X); top = Math.Max(top, point.Y);
            }
        }
        return double.IsPositiveInfinity(left) ? null : (left, bottom, right, top);
    }

    /// <summary>Uses selected PDF glyphs and PDF-unit positioning, never a separately shaped approximation.</summary>
    /// <remarks>A supplied diagnostic resolver returns private contours, or null only after proving that this glyph loses no paint. Font-cache eviction also releases its dependent outlines.</remarks>
    private static IEnumerable<(List<List<OfficePoint>> Contours, bool NominalBounds)> EnumerateGlyphPaintContours(
        RichSeg segment, string text, double x, double baseline, PdfCreateOptions options,
        Dictionary<byte[], IOfficeBoundedFontProgram> fontCache, PdfCreateOptions? encodingOptions = null,
        PdfTextShowCommand? paintCommand = null,
        Func<IOfficeBoundedFontProgram, int, double, GlyphPaintPlacement, List<List<OfficePoint>>?>? glyphOutline = null,
        Action? fontCacheCleared = null, Func<LayoutContext.DiagnosticPaintBounds, bool>? nominalContained = null,
        CancellationToken cancellationToken = default) {
        if (string.IsNullOrWhiteSpace(text)) yield break;
        PdfTextShowCommand command = paintCommand ?? (text == segment.Text && segment.KerningCommand != null ? segment.KerningCommand
            : EncodeTextShowCommand(text, segment.Font, segment.NamedFont, encodingOptions ?? options, segment.FeatureSettings,
                segment.TextDirection, segment.FontMetricScale, preservesPaintedGlyphs: segment.PreservesPaintedGlyphs));
        text = WithoutOptionalBreaks(text);
        IOfficeBoundedFontProgram? outline = GetGlyphPaintFont(segment, options, fontCache, fontCacheCleared);
        double size = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
        double scale = segment.HorizontalTextScaling / 100D;
        double cursor = 0D;
        if (outline == null) {
            if (command.ActualText != null && command.GlyphHex.Length == command.GlyphCount * 2) {
                var painted = new char[command.GlyphCount];
                for (int index = 0; index < painted.Length; index++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    painted[index] = PdfWinAnsiEncoding.Decode((byte)GetGlyphPaintId(command.GlyphHex, index * 2, count: 2));
                }
                text = new string(painted);
            }
            for (int index = 0; index < text.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                char value = text[index];
                if (!PdfStandardFontWidths.TryGetHorizontalBounds1000(segment.Font, value, out int left, out int right) ||
                    !PdfStandardFontWidths.TryGetVerticalBounds1000(segment.Font, value, out int bottom, out int top))
                    throw new NotSupportedException("The standard glyph has no qualified nominal paint metrics.");
                // AFM extrema enclose the glyph; the rectangle is not a filled glyph outline.
                if (right > left && top > bottom) {
                    double glyphLeft = x + cursor + left * size / 1000D * scale;
                    double glyphRight = glyphLeft + (right - left) * size / 1000D * scale;
                    double glyphBottom = baseline + bottom * size / 1000D, glyphTop = baseline + top * size / 1000D;
                    // A diagnostic caller proves containment from the rectangle's extrema, as it does for
                    // cached outline bounds, so a glyph that loses no paint needs no contour list.
                    var nominalBounds = new LayoutContext.DiagnosticPaintBounds(glyphLeft, glyphBottom, glyphRight, glyphTop);
                    if (nominalContained != null && nominalBounds.IsFinite && nominalContained(nominalBounds)) {
                        cursor += GetRichGlyphAdvance(segment, text, command, index, options);
                        continue;
                    }
                    yield return (new List<List<OfficePoint>> { new() {
                        new(glyphLeft, glyphBottom), new(glyphRight, glyphBottom), new(glyphRight, glyphTop), new(glyphLeft, glyphTop)
                    } }, true);
                }
                cursor += GetRichGlyphAdvance(segment, text, command, index, options);
            }
            yield break;
        }
        var advances = new RichGlyphAdvanceReader(segment, text, command, options);
        var glyphs = command.VisualGlyphs;
        string hex = command.GlyphHex;
        int count = glyphs?.Count ?? hex.Length / 4;
        // Synthetic styles belong to the segment's face, so they are resolved once, at the first painted glyph.
        bool syntheticStylesResolved = false;
        double shear = 0D;
        bool syntheticBold = false;
        for (int index = 0; index < count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            int glyphId = glyphs != null ? glyphs[index].GlyphId : GetGlyphPaintId(hex, index * 4);
            double offsetX = glyphs != null ? glyphs[index].OffsetX1000 * size / 1000D : 0D;
            double offsetY = glyphs != null ? glyphs[index].OffsetY1000 * size / 1000D : 0D;
            if (glyphId > 0) {
                // The writer's rounded PDF advances, rather than outline-engine advances, own every origin.
                if (!syntheticStylesResolved) {
                    shear = options.NeedsSyntheticOblique(segment.Font, segment.NamedFont) ? ContentStreamBuilder.SyntheticObliqueShear : 0D;
                    syntheticBold = options.NeedsSyntheticBold(segment.Font, segment.NamedFont);
                    syntheticStylesResolved = true;
                }
                var placement = new GlyphPaintPlacement(x + cursor, baseline, offsetX, offsetY, scale, shear, syntheticBold);
                List<List<OfficePoint>>? contours;
                if (glyphOutline != null) contours = glyphOutline(outline, glyphId, size, placement);
                else {
                    var shaped = new OfficeTextShapingResult(new[] { new OfficeShapedGlyph(glyphId, "x", 0) });
                    double ascent = ((IOfficeFontBaselineMetrics)outline).BaselineOffset(size);
                    contours = OfficeFontContours.Mutable(outline.GetShapedTextContoursBounded("x", shaped, 0D, -ascent, size, 65536, cancellationToken));
                }
                // The diagnostic resolver can prove containment without borrowing mutable placement points.
                if (contours == null) {
                    cursor += advances.Get(index);
                    continue;
                }
                foreach (var contour in contours) for (int p = 0; p < contour.Count; p++) {
                    contour[p] = placement.TransformPoint(contour[p]);
                }
                // The fill consumer can map its borrowed points before enumeration resumes.
                // Preserve placed points for the later synthetic stroke.
                OfficeFlattenedPathContour[]? strokePaths = syntheticBold
                    ? contours.Select(points => new OfficeFlattenedPathContour(points.ToArray(), true)).ToArray()
                    : null;
                yield return (contours, false);
                if (strokePaths != null) {
                    // Match native fill-and-stroke glyph paint through the shared
                    // stroke owner. Ink diagnostics must include the added weight.
                    yield return (OfficeStrokeGeometry.Create(strokePaths, ContentStreamBuilder.SyntheticBoldStrokeWidth(size),
                        OfficeStrokeLineCap.Butt, OfficeStrokeLineJoin.Round, 10D, null, 0D, 4D,
                        double.NegativeInfinity, double.NegativeInfinity, double.PositiveInfinity, double.PositiveInfinity,
                        cancellationToken), false);
                }
            }
            cursor += advances.Get(index);
        }
    }

    private static int GetGlyphPaintId(string hex, int offset, int count = 4) {
        int value = 0;
        for (int index = offset; index < offset + count; index++) {
            char digit = hex[index];
            value = (value << 4) | (digit <= '9' ? digit - '0' : (digit & ~32) - 'A' + 10);
        }
        return value;
    }

    // Font program bytes are shared by every document fork of a cached program. Parsing and
    // fingerprinting a large fallback font again for each document's paint diagnostics
    // dominated small conversions, so the parsed outline program is kept with those bytes.
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<byte[], IOfficeBoundedFontProgram> GlyphPaintFonts = new();

    private static IOfficeBoundedFontProgram LoadGlyphPaintFont(byte[] data) {
        if (GlyphPaintFonts.TryGetValue(data, out IOfficeBoundedFontProgram? shared)) return shared;
        IOfficeBoundedFontProgram font = (IOfficeBoundedFontProgram?)OfficeTrueTypeFont.LoadOrNull(data)
            ?? OfficeOpenTypeCffFont.TryLoad(data, null, out _) ?? throw new NotSupportedException("The selected PDF font has no inspectable outline program.");
        try {
            GlyphPaintFonts.Add(data, font);
        } catch (ArgumentException) {
            if (GlyphPaintFonts.TryGetValue(data, out shared)) return shared;
        }
        return font;
    }

    private static IOfficeBoundedFontProgram? GetGlyphPaintFont(RichSeg segment, PdfCreateOptions options,
        Dictionary<byte[], IOfficeBoundedFontProgram> fontCache, Action? fontCacheCleared = null) {
        byte[]? data = null;
        if (segment.NamedFont.HasValue) {
            if (options.TryGetNamedFontProgram(segment.NamedFont.Value, out var named) && named != null) data = named.FontDataForInspection;
            else if (options.TryGetNamedOpenTypeCffFontProgram(segment.NamedFont.Value, out var cff) && cff != null) data = cff.FontDataForInspection;
        }
        if (data == null) {
            if (options.TryGetEmbeddedStandardFontProgram(segment.Font, out var standard) && standard != null) data = standard.FontDataForInspection;
            else if (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(segment.Font, out var cff) && cff != null) data = cff.FontDataForInspection;
        }
        if (data == null) return null;
        if (fontCache.TryGetValue(data, out var cached)) return cached;
        IOfficeBoundedFontProgram font = LoadGlyphPaintFont(data);
        if (fontCache.Count >= 64) {
            fontCache.Clear();
            fontCacheCleared?.Invoke();
        }
        fontCache.Add(data, font);
        return font;
    }
}
