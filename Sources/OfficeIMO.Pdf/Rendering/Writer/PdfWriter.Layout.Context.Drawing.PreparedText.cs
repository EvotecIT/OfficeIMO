using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private OfficeCffOperationBudget? preparedDrawingCffBudget;

        /// <summary>Shows retained glyphs as text when the document embeds the font they were shaped with.</summary>
        private bool TryDrawPreparedGlyphText(OfficeDrawingText text, OfficePreparedTextShaping prepared, double originX, double originTopY) {
            if (prepared.Result.Direction != OfficeTextDirection.RightToLeft || prepared.SynthesizedStyle != OfficeFontStyle.Regular
                || text.WrapText || text.ShrinkToFit || text.StackedText || text.HasPadding || text.HasParagraphIndent
                || text.VerticalAlignment != OfficeTextVerticalAlignment.Top || text.OutlineStrokeColor.HasValue || text.FillSuppressed
                || text.Text != prepared.Text || text.RasterText != prepared.Text || text.FontMetricScale != 1D
                || !string.IsNullOrEmpty(text.FontPalette) && text.FontPalette != "normal") return false;
            OfficeDrawingText selected = currentOpts.ResolveDrawingFont(text);
            double size = text.Font.Size * text.BaselineScale, advance = text.TextAdvanceWidth ?? prepared.Measure(size);
            var run = new PdfTextRun(text.Text, text.Font.IsBold, text.Font.IsUnderline, ToPdfColor(text.Color ?? OfficeColor.Black),
                text.Font.IsItalic, text.Font.IsStrikethrough, global::OfficeIMO.OfficeLength.Points(size),
                ResolveDrawingTextFont(selected.Font.FamilyName), fontFamily: selected.Font.FamilyName,
                underlineStyle: text.UnderlineStyle, strikethroughStyle: text.StrikethroughStyle, decorationColor: ToPdfColor(text.DecorationColor))
                .WithTextDirection(OfficeTextDirection.RightToLeft);
            var segments = CreatePositionedTextLine(new[] { run }, size, size * 1.2D, currentOpts).Lines[0];
            if (segments.Count != 1 || ResolvePreparedDrawingFont(segments[0], currentOpts) is not { } font
                || !PdfExternalTextShaper.MatchesPreparedFont(prepared, font)) return false;
            // The text commands of a prepared run do not hold the tracking of the font.
            if (font.HasTracking) return false;
            // The outlines of a run whose pen moves backwards start at another origin.
            double signedAdvance = 0D;
            for (int index = 0; index < prepared.Result.Glyphs.Count; index++) {
                OfficeShapedGlyph glyph = prepared.Result.Glyphs[index];
                signedAdvance += (glyph.AdvanceWidth ?? font.GetGlyphWidth1000(glyph.GlyphId) * font.UnitsPerEm / 1000D) + prepared.Result.GetAdvanceAdjustment(index);
            }
            if (signedAdvance < 0D) return false;
            double frameX = originX + text.X, frameTopY = originTopY - text.Y;
            void Paint() => WriteDrawingPositionedRun(run, OfficeTextPlacement.ResolveLineLeft(frameX, text.Width, advance, text.Alignment),
                frameTopY - text.Font.Size - text.BaselineOffset, advance, frameX, frameTopY - text.Height, text.Width, text.Height,
                text.Color ?? OfficeColor.Black, text.DecorationColor, clipToFrame: text.ClipToFrame, prepared: prepared);
            if (text.HasFrameTransform)
                RenderEffectGroup(ToTopLeftPageTransform(text.CreateFrameTransform().CreateDestinationTransform(), originX, originTopY), 1D, Paint);
            else Paint();
            return true;
        }

        // A retained run belongs to its exact program, before profile aliases or fresh shaping can replace it.
        private void DrawPreparedDrawingTextAt(OfficeDrawingText text, OfficePreparedTextShaping prepared,
            double originX, double originTopY) {
            cancellationToken.ThrowIfCancellationRequested();
            if (text.WrapText || text.ShrinkToFit || text.StackedText || text.HasPadding || text.HasParagraphIndent ||
                text.VerticalAlignment != OfficeTextVerticalAlignment.Top || text.TextDirection == OfficeTextDirection.TopToBottom ||
                text.Font.IsUnderline || text.Font.IsStrikethrough || text.UnderlineStyle != OfficeTextDecorationStyle.None ||
                text.StrikethroughStyle != OfficeTextDecorationStyle.None || text.FontMetricScale != 1D ||
                text.OutlineStrokeColor.HasValue || text.FillSuppressed ||
                !string.Equals(text.RasterText, prepared.Text, StringComparison.Ordinal) ||
                !string.Equals(text.Text, prepared.Text, StringComparison.Ordinal) ||
                !string.IsNullOrEmpty(text.FontPalette) && text.FontPalette != "normal")
                throw new NotSupportedException(
                    "Prepared PDF glyphs require one unwrapped positioned horizontal monochrome slice without decorations or specialized text geometry.");

            double size = text.Font.Size * text.BaselineScale;
            double measuredAdvance = prepared.Measure(size);
            double advance = text.TextAdvanceWidth ?? measuredAdvance;
            if (double.IsNaN(advance) || double.IsInfinity(advance) || advance < 0D)
                throw new NotSupportedException("Prepared PDF glyphs require a finite nonnegative positioned advance.");
            double scaleX = measuredAdvance > 0D ? advance / measuredAdvance : 1D;
            double left = OfficeTextPlacement.ResolveLineLeft(0D, text.Width, advance, text.Alignment);
            double baselineOffset = prepared.Program is IOfficeFontBaselineMetrics metrics
                ? metrics.BaselineOffset(size) : prepared.Program.LineHeight(size) * .8D;
            const int MaximumOutlinePoints = 1_000_000;
            List<List<OfficePoint>> contours = prepared.GetStyledContours(baselineOffset, size,
                MaximumOutlinePoints, cancellationToken, preparedDrawingCffBudget ??= new OfficeCffOperationBudget());
            var commands = new List<OfficePathCommand>();
            foreach (List<OfficePoint> contour in contours) {
                cancellationToken.ThrowIfCancellationRequested();
                if (contour.Count < 3) continue;
                for (int index = 0; index < contour.Count; index++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    var point = new OfficePoint(left + contour[index].X * scaleX,
                        text.Font.Size + text.BaselineOffset + contour[index].Y);
                    commands.Add(index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point));
                }
                commands.Add(OfficePathCommand.Close());
            }
            OfficeShape? shape = commands.Count == 0 ? null : OfficeShape.Path(text.Width, text.Height, commands);
            if (shape != null) {
                shape.FillColor = text.Color ?? OfficeColor.Black;
                shape.FillRule = OfficeFillRule.NonZero;
                shape.StrokeColor = null;
            }
            double frameX = originX + text.X;
            double frameTopY = originTopY - text.Y;
            void Paint() {
                var content = new ContentStreamBuilder(sb).SaveState();
                if (text.ClipToFrame)
                    content.Rectangle(frameX, frameTopY - text.Height, text.Width, text.Height).ClipPath().EndPath();
                if (shape != null) DrawShapeGeometryAt(shape, frameX, frameTopY - text.Height);
                content.RestoreState();
            }
            void PaintLogical() {
                if (_suppressCanvasActualTextChildren) { Paint(); return; }
                bool previousStructure = _suppressCanvasStructureRegistration;
                _suppressCanvasStructureRegistration |= _suppressCanvasAccessibilityWrappers;
                try {
                    RenderLogicalText(prepared.Text, frameX + left,
                        frameTopY - text.Font.Size - text.BaselineOffset, Paint, advance, size);
                } finally {
                    _suppressCanvasStructureRegistration = previousStructure;
                }
            }
            if (text.HasFrameTransform) {
                OfficeTransform transform = ToTopLeftPageTransform(
                    text.CreateFrameTransform().CreateDestinationTransform(), originX, originTopY);
                RenderEffectGroup(transform, 1D, PaintLogical);
            } else PaintLogical();
            pageDirty = true;
        }
    }
}
