using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private const int MaximumCachedDecorationInk = 4096;
    private readonly Dictionary<(IOfficeFontProgram Program, int GlyphId, double Size, double Top, double Bottom, bool Slanted), (double Left, double Right)?>
        _decorationInk = new();

    /// <summary>
    /// Finds where the glyphs of a run reach into a line, as g, p and y do into an underline, with the line's own thickness
    /// left free on both sides. Distances are from the start and the baseline of the text. Returns null when no glyph does
    /// or the outlines are not known.
    /// </summary>
    private List<(double Start, double End)>? ResolveDecorationInkGaps(HtmlRenderText text, HtmlRenderBoxStyle style,
        double top, double bottom, double clearance) {
        double size = style.Font.Size;
        double paintedWidth = text.TextPaintWidth ?? text.TextAdvanceWidth ?? text.Width;
        if (!IsUsableFontSize(size) || string.IsNullOrWhiteSpace(text.Text)) return null;
        var ink = new List<(double Start, double End)>();
        double cursor = 0D;
        if (text.PreparedShaping is OfficePreparedTextShaping prepared) {
            if (!prepared.TryPlaceGlyphs(size, _cancellationToken, out OfficePlacedGlyph[] glyphs)) return null;
            Collect(prepared.Program, glyphs, prepared.SynthesizedStyle);
        } else {
            foreach (OfficeFontFallbackRun run in _fonts.PlanFallbackRuns(text.Text, style.Font.FamilyName, style.FontDescriptor)) {
                IOfficeFontProgram? program = _fonts.ResolveForText(run.Text, run.FamilyName, style.FontDescriptor, size, out OfficeFontStyle resolved);
                if (program is not IOfficeGlyphRunFontProgram placing
                    || !placing.TryPlaceGlyphs(run.Text, null, size, _cancellationToken, out OfficePlacedGlyph[] glyphs)) return null;
                Collect(program, glyphs, style.Font.Style & ~resolved & ~style.UnsynthesizedStyles);
            }
        }
        if (ink.Count == 0 || cursor <= 0D) return null;

        double scale = paintedWidth / cursor;
        for (int index = 0; index < ink.Count; index++) ink[index] = (ink[index].Start * scale - clearance, ink[index].End * scale + clearance);
        return ink;

        void Collect(IOfficeFontProgram program, OfficePlacedGlyph[] glyphs, OfficeFontStyle synthesized) {
            bool slanted = (synthesized & OfficeFontStyle.Italic) != 0;
            double growth = (synthesized & OfficeFontStyle.Bold) != 0 ? size * HtmlRenderText.SyntheticBoldWeight / 2D : 0D;
            foreach (OfficePlacedGlyph glyph in glyphs) {
                // Unless CSS asks for all gaps, lines pass under ideographs, kana, hangul and emoji without any, as in browsers.
                if (glyph.Text.Length > 0 && (style.DecorationInkSkipping == HtmlDecorationInkSkipping.All || !OfficeUnicodeTextData.IsEastAsianWide(
                        char.IsSurrogatePair(glyph.Text, 0) ? char.ConvertToUtf32(glyph.Text, 0) : glyph.Text[0]))
                    && ResolveGlyphInk(program, glyph.GlyphId, size, top + glyph.OffsetY, bottom + glyph.OffsetY, slanted) is { } span)
                    ink.Add((cursor + glyph.OffsetX + span.Left - growth, cursor + glyph.OffsetX + span.Right + growth));
                cursor += glyph.Advance;
            }
        }
    }

    private (double Left, double Right)? ResolveGlyphInk(IOfficeFontProgram program, int glyphId, double size, double top, double bottom, bool slanted) {
        var key = (program, glyphId, size, top, bottom, slanted);
        if (_decorationInk.TryGetValue(key, out (double Left, double Right)? known)) return known;
        (double Left, double Right)? ink = null;
        try {
            if (((IOfficeGlyphRunFontProgram)program).TryGetGlyphContours(glyphId, size, _cancellationToken, out List<List<OfficePoint>> contours))
                ink = MeasureInkBetween(contours, top, bottom, slanted);
        } catch (Exception exception) when (exception is not OperationCanceledException) {
            // The line only makes room for the glyph. An outline that cannot be read leaves it continuous.
        }
        if (_decorationInk.Count >= MaximumCachedDecorationInk) _decorationInk.Clear();
        _decorationInk.Add(key, ink);
        return ink;
    }

    private static (double Left, double Right)? MeasureInkBetween(List<List<OfficePoint>> contours, double top, double bottom, bool slanted) {
        double left = double.PositiveInfinity, right = double.NegativeInfinity;
        foreach (List<OfficePoint> contour in contours) {
            for (int index = 0; index < contour.Count; index++) {
                OfficePoint start = contour[index], end = contour[(index + 1) % contour.Count];
                if (start.Y > end.Y) (start, end) = (end, start);
                if (end.Y <= top || start.Y >= bottom) continue;
                Include(Math.Max(start.Y, top));
                Include(Math.Min(end.Y, bottom));

                void Include(double y) {
                    double x = end.Y > start.Y ? start.X + (end.X - start.X) * (y - start.Y) / (end.Y - start.Y) : start.X;
                    if (slanted) x -= y * HtmlRenderText.SyntheticItalicShear;
                    left = Math.Min(left, x);
                    right = Math.Max(right, x);
                }
            }
        }
        return right > left ? (left, right) : null;
    }
}
