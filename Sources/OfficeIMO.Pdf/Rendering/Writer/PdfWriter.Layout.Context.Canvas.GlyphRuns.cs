using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        // A stroke thickens every edge, while outlined synthetic bold widens a glyph sideways only. Averaged over all edge
        // directions, a stroke of 2/pi of that widening adds the same ink.
        private const double HorizontalBoldInkRatio = 2D / Math.PI;

        private void RenderCanvasGlyphRuns(PdfCanvasGlyphRunsItem item) {
            EnsurePage();
            OfficeColor color = PdfThemeColors.Literal(item.Color);
            // A stroked and filled glyph paints twice, and color artwork has opacities of its own, so the opacity of the
            // text must apply to the finished line.
            bool group = color.A < 255 && !item.StrokeColor.HasValue && item.Runs.Any(run => run.SyntheticBold
                || currentOpts.TryGetNamedFontProgram(run.Face, out PdfTrueTypeFontProgram? program) && program?.HasPaintedColorArt == true);
            string? structureType = _suppressCanvasAccessibilityWrappers ? null : MapCanvasTextStructureType(item.StructureRole);
            int? markedContentId = structureType == null ? null
                : RegisterTextStructureElement(structureType, _canvasStructureParentElement, logicalOrder: item.LogicalOrder);
            if (markedContentId.HasValue && structureType == "Span") currentPage!.StructElements[currentPage.StructElements.Count - 1].IsPlainCanvasTextSpan = true;
            AppendMarkedContentBegin(sb, structureType, markedContentId);
            if (group) RenderEffectGroup(OfficeTransform.Identity, color.A / 255D, () => WriteCanvasGlyphRuns(item, color, opacityState: null));
            else WriteCanvasGlyphRuns(item, color, EnsureGraphicsState(color.A / 255D, (item.StrokeColor?.A ?? 255) / 255D));
            AppendMarkedContentEnd(sb, markedContentId);
            pageDirty = true;
        }

        private void WriteCanvasGlyphRuns(PdfCanvasGlyphRunsItem item, OfficeColor color, string? opacityState) {
            double baseline = currentOpts.PageHeight.ToPoints() - item.Baseline;
            var content = new ContentStreamBuilder(sb) { SyntheticBoldScale = HorizontalBoldInkRatio }.SaveState();
            if (opacityState != null) content.GraphicsState(opacityState);
            // The graphics state or the group applies the alpha, so color artwork must not find it in the fill too.
            content.FillColor(color.A == 0 ? OfficeColor.Black : OfficeColor.FromRgb(color.R, color.G, color.B));
            OfficeColor? stroke = item.StrokeColor.HasValue ? PdfThemeColors.Literal(item.StrokeColor.Value) : null;
            if (stroke.HasValue) content.StrokeColor(ToPdfColor(stroke.Value) ?? OfficeColor.Black).LineWidth(item.StrokeWidth);
            content.BeginText();
            // 1 strokes the glyphs, 2 fills and then strokes them.
            if (stroke.HasValue) content.TextRenderingMode(color.A == 0 ? 1 : 2);
            bool scaled = Math.Abs(item.HorizontalScale - 1D) > 0.00001D;
            if (scaled) content.HorizontalTextScaling(item.HorizontalScale * 100D);
            foreach (PdfCanvasGlyphRun run in item.Runs) {
                cancellationToken.ThrowIfCancellationRequested();
                content.Font(run.Face.ResourceName, item.FontSize, syntheticBold: run.SyntheticBold && !stroke.HasValue);
                if (stroke.HasValue)
                    content.LineWidth(item.StrokeWidth + (run.SyntheticBold ? ContentStreamBuilder.SyntheticBoldStrokeWidth(item.FontSize) * HorizontalBoldInkRatio : 0D));
                content.SyntheticSlant = (run.Skew, run.Shift);
                content.TextMatrix(1D, 0D, run.Skew, 1D, run.X, baseline)
                    .ShowText(CreateGlyphRunCommand(run), item.FontSize, suppressActualText: _suppressCanvasActualTextChildren);
                currentPage!.UsedNamedFonts.Add(run.Face);
            }
            content.EndText().RestoreState();
        }

        private PdfTextShowCommand CreateGlyphRunCommand(PdfCanvasGlyphRun run) {
            if (currentOpts.TryGetNamedFontProgram(run.Face, out PdfTrueTypeFontProgram? trueType) && trueType != null)
                return trueType.ToPlacedTextShowCommand(BuildPlacedGlyphRun(run, trueType.GlyphCount, trueType.GetGlyphWidth1000,
                    trueType.RecordGlyphUsage, trueType.RecordClusterGlyphText), run.Palette);
            if (currentOpts.TryGetNamedOpenTypeCffFontProgram(run.Face, out PdfOpenTypeCffFontProgram? cff) && cff != null)
                return cff.ToTextShowCommand(BuildPlacedGlyphRun(run, cff.GlyphCount, cff.GetGlyphWidth1000,
                    cff.RecordGlyphUsage, cff.RecordClusterGlyphText));
            throw new InvalidOperationException("The embedded font '" + run.Face.FamilyName + "' of a placed glyph run is not available on this page.");
        }

        private static PdfGlyphRun BuildPlacedGlyphRun(PdfCanvasGlyphRun run, int glyphCount, Func<int, int> getGlyphWidth1000,
            Action<int, string> recordGlyphUsage, Action<int, string> recordClusterText) {
            double unit = 1000D / run.GlyphUnitsPerEm;
            var glyphs = new List<PdfGlyphInfo>(run.Glyphs.Count);
            // Every pen is rounded from its exact position, so the error does not grow along the line. The font's own
            // width is kept while the pen stays within one unit of that position, which leaves most glyphs unadjusted.
            double exact = 0D;
            long written = 0L;
            foreach (OfficePlacedGlyph glyph in run.Glyphs) {
                if (glyph.GlyphId <= 0 || glyph.GlyphId >= glyphCount)
                    throw new InvalidOperationException("A placed glyph is outside the embedded font '" + run.Face.FamilyName + "'.");
                exact += glyph.Advance * unit;
                int nominal = getGlyphWidth1000(glyph.GlyphId);
                int advance = Math.Abs(written + nominal - exact) <= 1D ? nominal : checked((int)(Math.Round(exact) - written));
                written += advance;
                recordGlyphUsage(glyph.GlyphId, glyph.Text);
                glyphs.Add(new PdfGlyphInfo(glyph.GlyphId, glyph.Text, glyph.TextIndex, nominal, advance, 0,
                    checked((int)Math.Round(glyph.OffsetX * unit)), checked((int)Math.Round(glyph.OffsetY * unit)), glyph.ClusterStart));
            }
            PdfGlyphClusters.ReportClusterText(glyphs, recordClusterText);
            string? replacement = PdfCanvasGlyphRun.NeedsReplacementText(run.Text, run.Glyphs) ? run.Text : null;
            return new PdfGlyphRun(glyphs, Array.Empty<PdfTextEncodingDiagnostic>(), replacement,
                run.RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight, preserveGlyphUnicode: replacement == null);
        }
    }
}
