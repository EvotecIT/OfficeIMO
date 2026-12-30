namespace OfficeIMO.Drawing;

public sealed partial class OfficeTrueTypeFont : IOfficeGlyphRunFontProgram {
    bool IOfficeGlyphRunFontProgram.TryPlaceGlyphs(string text, OfficeTextShapingResult? result, double fontSize,
        CancellationToken cancellationToken, out OfficePlacedGlyph[] glyphs) {
        glyphs = Array.Empty<OfficePlacedGlyph>();
        if (string.IsNullOrEmpty(text)) return false;
        OfficeTrueTypeVariations.WorkBudget? workBudget = _variations?.CreateWorkBudget();
        if (result != null) {
            return CreateShapedTextRun(text, result, workBudget, cancellationToken).TryPlaceGlyphs(result, fontSize, out glyphs);
        }

        var glyphIds = new List<int>(text.Length);
        var scalars = new List<int>(text.Length);
        var textIndexes = new List<int>(text.Length);
        for (int index = 0; index < text.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int textIndex = index;
            int glyph = ReadMappedGlyph(text, ref index, out int scalar);
            if (glyph < 0) continue;
            // A missing glyph and a synthesized space have no glyph id that a font file could show.
            if (glyph == 0) return false;
            glyphIds.Add(glyph);
            scalars.Add(scalar);
            textIndexes.Add(textIndex);
        }
        if (glyphIds.Count == 0) return false;
        bool[]? boundaries = TrackingBoundaries(text, textIndexes);
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(glyphIds, scalars);
        double scale = ScaleFor(fontSize), tracking = HorizontalTracking(fontSize);
        glyphs = OfficePlacedGlyph.FromScalars(text, glyphIds, textIndexes,
            index => checked(AdvanceWidth((ushort)glyphIds[index], workBudget, cancellationToken) + positioning[index].XAdvance) * scale
                + (boundaries == null || boundaries[index] ? tracking : 0D),
            index => positioning[index].XPlacement * scale);
        return true;
    }

    bool IOfficeGlyphRunFontProgram.TryGetGlyphContours(int glyphId, double fontSize, CancellationToken cancellationToken,
        out List<List<OfficePoint>> contours) {
        if (!TryGetGlyphOutline(glyphId, OfficePlacedGlyph.MaximumOutlinePoints, cancellationToken, out contours)) return false;
        double scale = ScaleFor(fontSize);
        foreach (List<OfficePoint> contour in contours) {
            for (int index = 0; index < contour.Count; index++)
                contour[index] = new OfficePoint(contour[index].X * scale, -contour[index].Y * scale);
        }
        return true;
    }

    internal sealed partial class ShapedTextRun {
        internal bool TryPlaceGlyphs(OfficeTextShapingResult source, double fontSize, out OfficePlacedGlyph[] glyphs) {
            glyphs = Array.Empty<OfficePlacedGlyph>();
            if (Direction == OfficeTextDirection.TopToBottom || _advanceWidth < 0L || source.Glyphs.Count != _glyphs.Length) return false;
            double scale = _font.ScaleFor(fontSize), tracking = SignedTracking(fontSize);
            var placed = new OfficePlacedGlyph[_glyphs.Length];
            for (int index = 0; index < placed.Length; index++) {
                PositionedGlyph glyph = _glyphs[index];
                OfficeShapedGlyph shaped = source.Glyphs[index];
                placed[index] = new OfficePlacedGlyph(glyph.GlyphId,
                    glyph.AdvanceWidth * scale + (glyph.TrackingBoundary ? tracking : 0D),
                    glyph.OffsetX * scale, glyph.OffsetY * scale,
                    shaped.UnicodeText, shaped.TextIndex, source.GetLogicalClusterStart(index));
            }
            glyphs = placed;
            return true;
        }
    }
}
