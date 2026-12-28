namespace OfficeIMO.Pdf;

internal sealed partial class ContentStreamBuilder {
    // A glyph at its layout position is moved there once the pen is more than this many steps away, so most need no adjustment.
    private const double GridPenTolerance = 0.35D;
    // Glyphs that advance by whole steps let the font's widths drift this far, as a share of the font size, first. The device
    // adds up the drift in single precision, which decides the many widths that end exactly there.
    private const float GridDriftTolerance = 0.003F;
    private const double GridStartTolerance = 0.1D;
    // The painted line may run this many steps ahead of or behind the layout before a glyph takes up the difference.
    private const double GridLayoutTolerance = 1.5D;
    // Text is measured in pieces of at most this many steps, and every piece ends where its layout does.
    private const double GridMeasure = 1024D;
    // Smaller same-line moves restate the layout position between runs rather than move the text.
    private const double MaximumGridRestatement = 0.02D;
    private double _gridOrigin;

    /// <summary>
    /// When set, takes where each glyph shown on the grid starts on the page and the font size it is painted in, for a shadow of
    /// the same glyphs. Text that is not on a grid adds nothing.
    /// </summary>
    internal List<(PdfGlyphInfo Glyph, double X, double FontSize)>? GridGlyphs { get; set; }

    /// <summary>
    /// Paints glyphs the way a layout made for a fixed-resolution device does: the font size and every advance are whole
    /// steps of the grid, and single-step corrections keep the line on its layout. The tracked text position stays the
    /// unrounded layout position. Returns false, writing nothing, for text that is not on a grid or not upright.
    /// </summary>
    private bool TryWriteGridGlyphs(IReadOnlyList<PdfGlyphInfo> glyphs, PdfTextShowCommand command, double fontSize, double textRise, int start, int limit, bool directional) {
        if (command.Pinner?.TextPlacement is not { } placement || !T._positionKnown || T._fontResource == null || T._textA != 1D || T._textB != 0D) return false;
        for (int index = start; index < limit; index++) {
            PdfGlyphInfo glyph = glyphs[index];
            if (glyph.OffsetY1000 != 0 || glyph.AdvanceWidth1000 < 0) return false;
        }
        double unit = placement.Unit;
        double device = placement.GetDeviceSize(fontSize), painted = placement.GetWrittenFontSize(device);
        UsePaintedFontSize(painted);

        double scale = T._textScale;
        double tracking = (command.Tracking?.GetAdjustment(fontSize / command.FontMetricScale) ?? 0D) * fontSize / command.UnitsPerEm * scale
            * (command.NegativeTracking ? -1D : 1D);
        double layout = T._textE;
        double pen = layout + T._penOffset;
        double measure = placement.AdvanceScale / unit;
        if (!T._onGrid || Math.Abs(T._gridPosition - T._gridStart - (layout - T._gridStartLayout) * measure) > GridLayoutTolerance + 1D) {
            T._gridPosition = T._gridStart = placement.GetColumn(layout, _gridOrigin);
            T._gridStartLayout = layout;
            T._gridPlacement = placement;
            T._onGrid = false;
        }
        bool continues = T._onGrid && CanExtendShow(painted);
        T._onGrid = true;
        // The first glyph of a run sits exactly on the grid, as there is room for the adjustment.
        double tolerance = GridStartTolerance * unit;
        bool open = false;
        bool rightToLeft = PdfGlyphClusters.ReadRightToLeft(glyphs, start, limit);
        for (int index = start; index < limit;) {
            int clusterStart = index;
            index = rightToLeft ? PdfGlyphClusters.EndRightToLeft(glyphs, clusterStart, limit) : PdfGlyphClusters.End(glyphs, clusterStart, limit);
            bool representable = true;
            int[] codes = ResolveClusterCodes(glyphs, clusterStart, index, command.Pinner, directional || rightToLeft, ref representable);
            string? logical = representable ? null : BuildClusterLogicalText(glyphs, clusterStart, index).ToString();
            bool marked = !string.IsNullOrEmpty(logical);
            if (marked) {
                if (open) CloseShow();
                open = false;
                _sb.Append("/Span << /ActualText ");
                PdfSyntaxEscaper.AppendTextStringCancellable(_sb, rightToLeft ? PdfGlyphClusters.GetReplacementText(logical!) : logical!, default);
                _sb.Append(" >> BDC\n");
            }
            if (!open) OpenShow(painted);
            open = true;
            for (int glyphIndex = clusterStart; glyphIndex < index; glyphIndex++) {
                PdfGlyphInfo glyph = glyphs[glyphIndex];
                double spacing = T._textCharacterSpacing * scale + (command.TrackingBoundaries != null && command.TrackingBoundaries[glyphIndex] ? tracking : 0D);
                double justification = command.GetJustificationAdvance(glyphIndex);
                double width1000 = command.Pinner.GetDesignWidth1000(glyph.GlyphId, glyph.NominalWidth1000) + glyph.AdvanceWidth1000 - glyph.NominalWidth1000;
                double layoutEnd = layout + width1000 * fontSize / 1000D * scale + spacing + justification;
                double steps = placement.GetAdvanceSteps(width1000 * device / 1000D * scale + justification) + placement.GetSpacingSteps(spacing);
                double measured = (layoutEnd - T._gridStartLayout) * measure;
                if (measured > GridMeasure) {
                    MoveGridPosition(T._gridStart + Math.Floor((layout - T._gridStartLayout) * measure + 0.5D) - T._gridPosition);
                    T._gridStart = T._gridPosition;
                    T._gridStartLayout = layout;
                } else {
                    // A glyph that would end too far from its layout starts one step off instead.
                    double ahead = T._gridPosition - T._gridStart + steps - measured;
                    if (ahead > GridLayoutTolerance) MoveGridPosition(-1D);
                    else if (ahead < -GridLayoutTolerance) MoveGridPosition(1D);
                }
                // A run and a hyphen each start exactly on the grid again, and so does the text after the hyphen.
                bool hyphen = glyph.UnicodeText == "-";
                if (placement.WholeAdvances && (T._gridRestart || hyphen || glyph.TextIndex >= T._gridBlockStart)) {
                    continues = false;
                    if (glyph.TextIndex >= T._gridBlockStart) T._gridBlockStart += PdfTextPlacement.RunBlockLength;
                    tolerance = GridStartTolerance * unit;
                }
                T._gridRestart = hyphen;
                double offset = glyph.OffsetX1000 * fontSize / 1000D * scale, adjustment = 0D;
                if (continues && placement.WholeAdvances) {
                    double drift = T._gridDrift - offset / unit, em = painted * scale / unit;
                    if (Math.Abs((float)drift) > (float)(GridDriftTolerance * (float)em)) adjustment = TakeGridDrift(drift * 1000D / em, offset / unit);
                } else {
                    double target = (placement.WholeAdvances ? placement.GetX(T._gridPosition, placement.PageWidth) : layout) + offset;
                    if (Math.Abs(target - pen) > tolerance) adjustment = Math.Round((pen - target) * 1000D / painted / scale);
                    T._gridDrift = offset / unit;
                    continues = true;
                }
                if (adjustment != 0D) {
                    ShowNumberElement(adjustment);
                    pen -= adjustment * painted / 1000D * scale;
                }
                tolerance = GridPenTolerance * unit;
                GridGlyphs?.Add((glyph, pen, painted));
                ShowGlyphElement(codes[glyphIndex - clusterStart]);
                double advance = glyph.NominalWidth1000 * painted / 1000D * scale + T._textCharacterSpacing * scale;
                pen += advance;
                layout = layoutEnd;
                T._gridPosition += steps;
                float width = (float)((float)(glyph.NominalWidth1000 / 1000F) * (float)(painted * scale / unit) + (float)(T._textCharacterSpacing * scale / unit));
                T._gridDrift = (float)((float)T._gridDrift + (float)(width - (float)placement.GetWrittenSteps(steps)));
                T._gridSteps = steps;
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
        T._gridBlockStart = int.MaxValue;
        T._penOffset = pen - layout;
        T._gridAfterSpace = limit > start && glyphs[limit - 1].UnicodeText == " ";
        return true;
    }

    /// <summary>Has positions on the device grid count from the left edge of the text column or table cell of the text that follows.</summary>
    public ContentStreamBuilder GridOrigin(double x) {
        _gridOrigin = x;
        return this;
    }

    /// <summary>Has the next glyph start exactly on its grid position, as the first one of a source run does.</summary>
    public void RestartGlyphGrid() => T._gridRestart = true;

    /// <summary>
    /// Has the glyph of the character at <paramref name="textIndex"/> in the next text start exactly on its grid position, and the one
    /// at the start of every further block of a run. A block that starts in the space before the text has a negative index.
    /// </summary>
    public void RestartGlyphGridAt(int textIndex) => T._gridBlockStart = textIndex;

    // Widens or narrows the last glyph's advance.
    private void MoveGridPosition(double steps) {
        T._gridPosition += steps;
        T._gridDrift -= T._gridPlacement!.GetWrittenSteps(T._gridSteps + steps) - T._gridPlacement.GetWrittenSteps(T._gridSteps);
        T._gridSteps += steps;
    }

    /// <summary>
    /// Returns the adjustment that takes the pen back to the grid. The device drops the fraction and does not carry it on,
    /// so text written this way trails its grid slightly by the end of a line.
    /// </summary>
    private double TakeGridDrift(double drift, double remaining = 0D) {
        T._gridDrift = remaining;
        return Math.Truncate(drift + 0.5D);
    }

    /// <summary>Has text that goes on where the last glyphs end, in another font for example, keep their place on the grid.</summary>
    private bool TryContinueGrid(double e) {
        if (!T._onGrid || T._gridPlacement is not { WholeAdvances: true } placement) return false;
        double move = e - T._textE;
        if (Math.Abs(move) >= MaximumGridRestatement) {
            if (!T._gridAfterSpace || Math.Abs(move) > T._paintedFontSize) return false;
            T._gridPosition += Math.Floor(move / placement.Unit + 0.5D);
        }
        RestartGlyphGrid();
        return true;
    }

    /// <summary>Widens or narrows the space just written by whole steps, as justification does, and keeps the text on its grid.</summary>
    private bool TryMoveGridSpace(double e) {
        if (!T._onGrid || !T._gridAfterSpace || T._gridPlacement is not { WholeAdvances: true } placement) return false;
        MoveGridPosition(Math.Floor((e - T._textE) / placement.Unit + 0.5D));
        T._penOffset -= e - T._textE;
        double size = T._showFontSize * T._textScale / 1000D;
        double adjustment = TakeGridDrift(T._gridDrift * placement.Unit / size);
        OpenShow(T._showFontSize);
        ShowNumberElement(adjustment);
        CloseShow();
        T._penOffset -= adjustment * size;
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
