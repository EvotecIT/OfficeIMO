namespace OfficeIMO.Pdf;

internal sealed partial class ContentStreamBuilder {
    // A glyph is moved onto the grid once the pen is more than this many steps away, so most glyphs need no adjustment.
    private const double GridPenTolerance = 0.35D;
    private const double GridStartTolerance = 0.1D;
    // The painted line may run this many steps ahead of or behind the layout before a glyph takes up the difference.
    private const double GridLayoutTolerance = 1.2D;
    // Smaller same-line moves restate the layout position between runs rather than move the text.
    private const double MaximumGridRestatement = 0.02D;

    /// <summary>
    /// Paints glyphs the way a layout made for a fixed-resolution device does: the font size and every advance are whole
    /// steps of the grid, and single-step corrections keep the line on its layout. The tracked text position stays the
    /// unrounded layout position. Returns false, writing nothing, for text that is not on a grid or not upright.
    /// </summary>
    private bool TryWriteGridGlyphs(IReadOnlyList<PdfGlyphInfo> glyphs, PdfTextShowCommand command, double fontSize, double textRise, int start, int limit) {
        if (command.Pinner?.TextPlacement is not { } placement || !T._positionKnown || T._fontResource == null || T._textA != 1D || T._textB != 0D) return false;
        for (int index = start; index < limit; index++) {
            PdfGlyphInfo glyph = glyphs[index];
            if (glyph.OffsetY1000 != 0 || glyph.AdvanceWidth1000 < 0) return false;
        }
        double unit = placement.Unit;
        double painted = placement.SnapLength(fontSize);
        UsePaintedFontSize(painted);

        double scale = T._textScale;
        double tracking = (command.Tracking?.GetAdjustment(fontSize / command.FontMetricScale) ?? 0D) * fontSize / command.UnitsPerEm * scale
            * (command.NegativeTracking ? -1D : 1D);
        double layout = T._textE;
        double pen = layout + T._penOffset;
        if (!T._onGrid || Math.Abs(T._gridPosition - layout / unit) > GridLayoutTolerance + 1D) {
            T._gridPosition = placement.GetGridLine(layout);
            T._onGrid = true;
        }
        // The first glyph of a run sits exactly on the grid, as there is room for the adjustment.
        double tolerance = GridStartTolerance * unit;
        bool open = false;
        for (int index = start; index < limit;) {
            int clusterStart = index;
            index = PdfGlyphClusters.End(glyphs, clusterStart, limit);
            bool representable = true;
            int[] codes = ResolveClusterCodes(glyphs, clusterStart, index, command.Pinner, ref representable);
            string? logical = representable ? null : BuildClusterLogicalText(glyphs, clusterStart, index).ToString();
            bool marked = !string.IsNullOrEmpty(logical);
            if (marked) {
                if (open) CloseShow();
                open = false;
                _sb.Append("/Span << /ActualText ");
                PdfSyntaxEscaper.AppendTextStringCancellable(_sb, logical!, default);
                _sb.Append(" >> BDC\n");
            }
            if (!open) OpenShow(painted);
            open = true;
            for (int glyphIndex = clusterStart; glyphIndex < index; glyphIndex++) {
                PdfGlyphInfo glyph = glyphs[glyphIndex];
                double target = (placement.WholeAdvances ? placement.GetPosition(T._gridPosition) : layout) + glyph.OffsetX1000 * fontSize / 1000D * scale;
                if (Math.Abs(target - pen) > tolerance) {
                    double adjustment = Math.Round((pen - target) * 1000D / painted / scale);
                    ShowNumberElement(adjustment);
                    pen -= adjustment * painted / 1000D * scale;
                }
                tolerance = GridPenTolerance * unit;
                ShowGlyphElement(codes[glyphIndex - clusterStart]);
                double extra = T._textCharacterSpacing * scale + command.GetJustificationAdvance(glyphIndex)
                    + (command.TrackingBoundaries != null && command.TrackingBoundaries[glyphIndex] ? tracking : 0D);
                pen += glyph.NominalWidth1000 * painted / 1000D * scale + T._textCharacterSpacing * scale;
                layout += glyph.AdvanceWidth1000 * fontSize / 1000D * scale + extra;
                T._gridPosition += Math.Round((glyph.AdvanceWidth1000 * painted / 1000D * scale + extra) / unit);
                double ahead = T._gridPosition - layout / unit;
                if (ahead > GridLayoutTolerance) T._gridPosition--;
                else if (ahead < -GridLayoutTolerance) T._gridPosition++;
            }
            if (marked) {
                CloseShow();
                open = false;
                _sb.Append("EMC\n");
                OwnWrite();
            }
        }
        if (open) CloseShow();
        T._textE = layout;
        T._penOffset = pen - layout;
        return true;
    }

    /// <summary>Goes back from the size of text painted on the grid to the selected one, which all other text is spaced for.</summary>
    private void UseSelectedFontSize() {
        if (T._fontResource != null) UsePaintedFontSize(T._fontSize);
    }

    private void UsePaintedFontSize(double painted) {
        if (Math.Abs(T._paintedFontSize - painted) < 0.0005D) return;
        _sb.Append('/').Append(T._fontResource).Append(' ')
            .Append(T._fontPrecise && painted == T._fontSize ? PdfNumberFormatter.Precise(painted) : F(painted)).Append(" Tf\n");
        T._paintedFontSize = painted;
        OwnWrite();
    }
}
