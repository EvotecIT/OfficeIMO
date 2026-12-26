using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfPageCanvas {
    // The adapter has already shaped and placed the glyphs; the writer shows them from the embedded font as they are.
    internal PdfPageCanvas GlyphRuns(PdfCanvasGlyphRunsItem item) {
        _items.Add(item);
        return this;
    }
}

/// <summary>One line of already placed glyphs, written as text from embedded fonts. All distances are in points.</summary>
internal sealed class PdfCanvasGlyphRunsItem : PdfCanvasItem {
    internal PdfCanvasGlyphRunsItem(double x, double y, double baseline, double fontSize, double horizontalScale, OfficeColor color,
        PdfCanvasTextStructureRole structureRole, long? logicalOrder, IReadOnlyList<PdfCanvasGlyphRun> runs) : base(x, y) {
        Baseline = baseline;
        FontSize = fontSize;
        HorizontalScale = horizontalScale;
        Color = color;
        StructureRole = structureRole;
        LogicalOrder = logicalOrder;
        Runs = runs;
    }

    /// <summary>Distance of the baseline from the top of the page.</summary>
    internal double Baseline { get; }
    internal double FontSize { get; }
    internal double HorizontalScale { get; }
    internal OfficeColor Color { get; }
    /// <summary>Colour of the glyph outlines, painted over the fill; null without a stroke.</summary>
    internal OfficeColor? StrokeColor { get; init; }
    internal double StrokeWidth { get; init; }
    internal PdfCanvasTextStructureRole StructureRole { get; }
    internal long? LogicalOrder { get; }
    internal IReadOnlyList<PdfCanvasGlyphRun> Runs { get; }
}

internal sealed class PdfCanvasGlyphRun {
    internal PdfCanvasGlyphRun(PdfNamedFontFace face, double x, string text, bool rightToLeft, IReadOnlyList<OfficePlacedGlyph> glyphs,
        double glyphUnitsPerEm, bool syntheticBold = false, double skew = 0D, double shift = 0D, string? palette = null) {
        Face = face;
        X = x;
        Text = text;
        RightToLeft = rightToLeft;
        Glyphs = glyphs;
        GlyphUnitsPerEm = glyphUnitsPerEm;
        SyntheticBold = syntheticBold;
        Skew = skew;
        Shift = shift;
        Palette = palette;
    }

    internal PdfNamedFontFace Face { get; }
    /// <summary>Position of the first pen on the page, with any displacement of a synthetic style.</summary>
    internal double X { get; }
    internal string Text { get; }
    internal bool RightToLeft { get; }
    internal IReadOnlyList<OfficePlacedGlyph> Glyphs { get; }
    /// <summary>The font size for which the glyphs were placed.</summary>
    internal double GlyphUnitsPerEm { get; }
    internal bool SyntheticBold { get; }
    /// <summary>Horizontal displacement for each point above the baseline.</summary>
    internal double Skew { get; }
    /// <summary>The part of <see cref="X"/> that a synthetic style adds.</summary>
    internal double Shift { get; }
    /// <summary>The palette of color glyphs, or null for the font's own.</summary>
    internal string? Palette { get; }

    /// <summary>
    /// Readers that reorder right-to-left text themselves recover the source from the glyphs alone only when the
    /// whole run reads from right to left. Any other run whose glyphs are not in reading order needs its source text next to it.
    /// </summary>
    internal static bool NeedsReplacementText(string text, IReadOnlyList<OfficePlacedGlyph> glyphs) {
        if (!PdfExternalTextShaper.ContainsRightToLeftCharacter(text)) {
            for (int index = 1; index < glyphs.Count; index++)
                if (glyphs[index].ClusterStart < glyphs[index - 1].ClusterStart
                    || glyphs[index].TextIndex < glyphs[index - 1].TextIndex) return true;
            return false;
        }
        var infos = new PdfGlyphInfo[glyphs.Count];
        for (int index = 0; index < infos.Length; index++)
            infos[index] = new PdfGlyphInfo(glyphs[index].GlyphId, glyphs[index].Text, glyphs[index].TextIndex, 0);
        return !PdfExternalTextShaper.IsReversedLogicalRun(text, infos);
    }
}
