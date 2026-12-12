using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void DrawDrawingTextAt(OfficeDrawingText text, double originX, double originTopY, DrawingTextMetricsState textMetrics) {
            if (string.IsNullOrEmpty(text.Text)) return;
            if (text.GlyphTransform.HasValue) throw new NotSupportedException(
                "PDF drawing export does not support affine positioned glyphs; render the drawing to an image or SVG instead.");
            if (text.PreparedShaping is OfficePreparedTextShaping prepared) {
                DrawPreparedDrawingTextAt(text, prepared, originX, originTopY);
                return;
            }
            text = currentOpts.ResolveDrawingFont(text);
            if (text.TextDirection == OfficeTextDirection.TopToBottom) {
                if (!_suppressCanvasAccessibilityWrappers) {
                    RenderLogicalText(
                        text.Text,
                        originX + text.X + text.Width / 2D,
                        originTopY - text.Y,
                        () => DrawDrawingTextAt(text, originX, originTopY, textMetrics));
                    return;
                }
                if (TryDrawNativeVerticalText(text, originX, originTopY)) return;
                int scalar = char.ConvertToUtf32(text.Text, 0);
                currentOpts.AddTextShapingDiagnostics(new[] {
                    new PdfTextShapingDiagnostic(
                        "PdfDrawingVerticalText",
                        0,
                        scalar,
                        "Vertical",
                        "vertical-text-stacked-fallback",
                        "PDF retains the logical text but currently paints this top-to-bottom run as searchable stacked text rather than native vertical font glyph positioning.")
                });
            }
            if (!text.WrapText && !text.ShrinkToFit && !text.StackedText && !text.HasPadding
                && text.VerticalAlignment == OfficeTextVerticalAlignment.Top) {
                DrawDrawingPositionedText(text, originX, originTopY, textMetrics);
                return;
            }

            string value = text.StackedText ? StackTextElements(text.Text) : text.Text;
            int priorBaselineLevel = text.BaselineLevel == 0
                ? 0
                : text.BaselineLevel - Math.Sign(text.BaselineLevel);
            OfficeTextScriptGeometry priorScript = OfficeTextScriptGeometry.Resolve(
                Math.Max(0.001D, text.Font.Size),
                priorBaselineLevel,
                superscriptOffsetFactor: 0.35D,
                subscriptOffsetFactor: 0.18D);
            var run = new OfficeRichTextRun(
                value,
                priorScript.RenderedFontSize,
                text.Color ?? OfficeColor.Black,
                text.Font.IsBold,
                text.Font.IsItalic,
                text.Font.IsUnderline,
                text.Font.FamilyName,
                text.Font.IsStrikethrough,
                underlineStyle: text.UnderlineStyle,
                strikethroughStyle: text.StrikethroughStyle,
                baseline: text.Baseline);
            // Padding routes plain drawing text through rich layout. Measure and
            // paint with the same nominal advances requested by the source run.
            if (text.FeatureSettings.TryGetValue("kern", out int kern) && kern == 0)
                run = run.WithAutomaticPairKerningThreshold(0D);
            var richText = new OfficeDrawingRichText(
                new[] { run },
                text.X,
                text.Y,
                text.Width,
                text.Height,
                text.Alignment,
                text.LineHeight,
                text.VerticalAlignment,
                text.RotationDegrees,
                text.RotationCenterX,
                text.RotationCenterY,
                text.WrapText || text.StackedText,
                text.ShrinkToFit,
                text.FlipHorizontal,
                text.FlipVertical,
                text.Padding,
                text.ParagraphIndent);
            DrawDrawingRichTextAt(richText, originX, originTopY - priorScript.BaselineOffset, textMetrics, text.DecorationColor);
        }

        private void DrawDrawingPositionedText(OfficeDrawingText text, double originX, double originTopY,
            DrawingTextMetricsState textMetrics) {
            double size = text.Font.Size * text.BaselineScale;
            double frameX = originX + text.X;
            double frameTopY = originTopY - text.Y;
            OfficeTextDirection positionedDirection = text.TextDirection == OfficeTextDirection.TopToBottom
                ? OfficeTextDirection.Auto
                : text.TextDirection;
            void Paint() {
                double baseline = frameTopY - text.Font.Size - text.BaselineOffset;
                string[] lines = text.Text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
                foreach (string value in lines) {
                    double advance = lines.Length == 1 && text.TextAdvanceWidth.HasValue
                        ? text.TextAdvanceWidth.Value
                        : textMetrics.Value.MeasurePositionedText(value, size, text.Font.FamilyName, text.Font.Style, positionedDirection);
                    double x = OfficeTextPlacement.ResolveLineLeft(frameX, text.Width, advance, text.Alignment);
                    var run = new PdfTextRun(value, text.Font.IsBold, text.Font.IsUnderline,
                        ToPdfColor(text.Color ?? OfficeColor.Black), text.Font.IsItalic, text.Font.IsStrikethrough,
                        global::OfficeIMO.OfficeLength.Points(size), ResolveDrawingTextFont(text.Font.FamilyName), fontFamily: text.Font.FamilyName,
                        underlineStyle: text.UnderlineStyle, strikeStyle: text.StrikethroughStyle,
                        decorationColor: ToPdfColor(text.DecorationColor))
                        .WithFeatureSettings(text.FeatureSettings)
                        .WithTextDirection(positionedDirection)
                        .WithPaintedGlyphPreservation(text.PreservesPaintedGlyphs);
                    WriteDrawingPositionedRun(run, x, baseline, advance, frameX, frameTopY - text.Height, text.Width, text.Height,
                        text.Color ?? OfficeColor.Black, text.DecorationColor, clipToFrame: text.ClipToFrame);
                    baseline -= text.LineHeight ?? text.Font.Size * 1.2D;
                }
            }
            if (text.HasFrameTransform) {
                OfficeTransform transform = ToTopLeftPageTransform(text.CreateFrameTransform().CreateDestinationTransform(), originX, originTopY);
                RenderEffectGroup(transform, 1D, Paint);
            } else {
                Paint();
            }
        }

        private void DrawDrawingRichTextAt(OfficeDrawingRichText text, double originX, double originTopY, DrawingTextMetricsState textMetrics, OfficeColor? decorationColor = null) {
            if (text.Runs.Count == 0 || string.IsNullOrEmpty(text.PlainText)) return;

            void DrawContent() => DrawDrawingRichTextCore(text, originX + text.X, originTopY - text.Y, textMetrics, decorationColor);
            if (text.HasFrameTransform) {
                OfficeTransform pageTransform = ToTopLeftPageTransform(
                    text.CreateFrameTransform().CreateDestinationTransform(),
                    originX,
                    originTopY);
                RenderEffectGroup(pageTransform, 1D, DrawContent);
            } else {
                DrawContent();
            }
        }

        private void DrawDrawingRichTextCore(OfficeDrawingRichText text, double frameX, double frameTopY,
            DrawingTextMetricsState metrics, OfficeColor? decorationColor) {
            double contentX = frameX + text.Padding.Left;
            double contentTopY = frameTopY - text.Padding.Top;
            double width = text.Width - text.Padding.Horizontal;
            double height = text.Height - text.Padding.Vertical;
            if (width <= 0D || height <= 0D) return;

            OfficeDrawingTextMetrics textMetrics = metrics.Value;
            OfficeRichTextBlockLayout layout = OfficeDrawingTextLayout.CreateWithMetrics(text, width, height, textMetrics);
            double clipX = contentX, clipWidth = width;
            if ((!text.WrapText || text.NativePublisherFrame) && text.Paragraphs.Count > 0) {
                var paint = OfficeDrawingTextLayout.HorizontalPaintEnvelope(layout, textMetrics.MeasureSegmentHorizontalPaintBounds);
                double left = Math.Min(0D, paint.Left), right = Math.Max(width, paint.Right);
                clipX += left;
                clipWidth = right - left;
            }
            double lineTop = OfficeTextPlacement.ResolveTop(0D, height, layout.Height, text.VerticalAlignment) + layout.ContentOffsetY;
            double clipTop = 0D, clipBottom = height;
            if (text.NativePublisherFrame) {
                OfficeTextPaintBounds paint = OfficeDrawingTextLayout.PaintedBounds(layout,
                    textMetrics.MeasurePaintBounds, textMetrics.MeasureSegmentPaintBounds);
                clipTop = Math.Min(clipTop, lineTop + paint.Top);
                clipBottom = Math.Max(clipBottom, lineTop + paint.Bottom);
            }
            double clipY = contentTopY - clipBottom, clipHeight = clipBottom - clipTop;
            for (int index = 0; index < layout.Lines.Count; index++) {
                OfficeRichTextLine line = layout.Lines[index];
                double lineHeight = OfficeTextBlockRenderer.ResolveRichTextRenderLineHeight(line, layout.LineHeight);
                double baseline = OfficeTextBlockRenderer.ResolveRichTextRenderBaseline(line, lineTop, lineHeight, true);
                double lineLeft = contentX + line.OffsetX;
                double lineWidth = Math.Max(0D, width - line.OffsetX);
                bool justify = OfficeTextBlockRenderer.ShouldJustifyRichTextLine(line, index, layout.Lines.Count, lineWidth, text.Alignment);
                double cursor = OfficeTextPlacement.ResolveLineLeft(lineLeft, lineWidth, line.Width, text.Alignment);
                if (justify) {
                    var tokens = OfficeTextBlockRenderer.CreateRichTextRenderTokens(line, textMetrics.RichTextMeasurement);
                    double gapWidth = OfficeTextBlockRenderer.ResolveRichTextJustificationGap(tokens, lineWidth);
                    bool hasWord = false;
                    cursor = lineLeft;
                    for (int tokenIndex = 0; tokenIndex < tokens.Count; tokenIndex++) {
                        var token = tokens[tokenIndex];
                        double advance = token.Width;
                        if (token.IsWhitespace && hasWord && OfficeTextBlockRenderer.HasWordAfter(tokens, tokenIndex + 1)) advance += gapWidth;
                        Paint(token.Segment, token.Text, cursor, baseline, advance);
                        cursor += advance;
                        hasWord |= !token.IsWhitespace;
                    }
                } else {
                    foreach (OfficeRichTextSegment segment in line.Segments) {
                        Paint(segment, segment.Text, cursor, baseline, segment.Width);
                        cursor += segment.Width;
                    }
                }
                lineTop += lineHeight;
            }

            void Paint(OfficeRichTextSegment segment, string value, double x, double baseline, double advance) {
                double size = OfficeTextBlockRenderer.ResolveRichTextRenderedFontSize(segment);
                double renderedBaseline = OfficeTextBlockRenderer.ResolveRichTextRenderedBaseline(segment, baseline);
                if (segment.TabLinePaint is { } leader) {
                    var content = new ContentStreamBuilder(sb).SaveState()
                        .Rectangle(clipX, clipY, clipWidth, clipHeight).ClipPath().EndPath();
                    DrawShapeGeometryAt(leader.ToShape(), x + leader.Left, contentTopY - renderedBaseline - leader.Bottom);
                    content.RestoreState();
                }
                if (value.Length == 0) return;
                var run = new PdfTextRun(value, segment.Bold, segment.Underline, ToPdfColor(segment.Color),
                    segment.Italic, segment.Strikethrough, global::OfficeIMO.OfficeLength.Points(size), ResolveDrawingTextFont(segment.FontFamily),
                    linkUri: segment.LinkUri, linkDestinationName: segment.LinkDestinationName,
                    backgroundColor: ToPdfColor(segment.BackgroundColor),
                    fontFamily: segment.FontFamily, underlineStyle: segment.UnderlineStyle,
                    strikeStyle: segment.StrikethroughStyle, decorationColor: ToPdfColor(decorationColor))
                    .WithFeatureSettings(segment.KerningFeatures ?? OfficeTextFeatureSettings.Default);
                WriteDrawingPositionedRun(run, x, contentTopY - renderedBaseline, advance,
                    clipX, clipY, clipWidth, clipHeight, segment.Color, decorationColor,
                    prepared: segment.PreparedShaping);
            }
        }

        private void WriteDrawingPositionedRun(PdfTextRun run, double x, double baseline, double advance,
            double clipX, double clipY, double clipWidth, double clipHeight, OfficeColor foregroundColor,
            OfficeColor? decorationColor, bool clipToFrame = true, OfficePreparedTextShaping? prepared = null) {
            double size = run.FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
            var runs = new[] { run };
            var line = CreatePositionedTextLine(runs, size, size * 1.2D, currentOpts);
            if (prepared != null) {
                if (prepared.Text != run.Text || line.Lines[0].Count != 1)
                    throw new InvalidOperationException("Prepared drawing text must retain its exact single-font source slice.");
                RichSeg selected = line.Lines[0][0];
                PdfTrueTypeFontProgram font = ResolvePreparedDrawingFont(selected, currentOpts)
                    ?? throw new InvalidOperationException("Prepared drawing text requires its embedded TrueType font.");
                line.Lines[0][0] = selected.WithPreparedGlyphs(
                    PdfExternalTextShaper.BuildPreparedTextCommand(prepared, font, size), prepared.Measure(size));
            }
            double actualWidth = MeasureRichLineWidth(line.Lines[0], currentOpts);
            double scale = actualWidth > 0D && advance > 0D ? advance / actualWidth : 1D;
            // Apply glyph and decoration alpha inside transformed paint, independently
            // of run backgrounds and the containing transparency group.
            bool syntheticBold = line.Lines[0].Any(segment => currentOpts.NeedsSyntheticBold(segment.Font, segment.NamedFont));
            bool groupWeight = syntheticBold && foregroundColor.A < 255;
            string? foregroundState = groupWeight ? null : EnsureGraphicsState(foregroundColor.A / 255D, 1D);
            string? decorationState = run.Underline || run.Strike
                ? EnsureGraphicsState(1D, (decorationColor ?? foregroundColor).A / 255D)
                : null;
            void Paint() {
                WriteClippedRichParagraph(sb, new RichParagraphBlock(runs, OfficeAlignment.Left, null),
                    line.Lines, line.LineHeights, currentOpts, baseline, size, size * 1.2D,
                    currentPage!.Annotations, x + (clipX - x) / scale, clipY, clipWidth / scale,
                    clipHeight, x, Math.Max(0.001D, actualWidth), suppressActualText: _suppressCanvasActualTextChildren,
                    foregroundGraphicsState: foregroundState, decorationGraphicsState: decorationState,
                    clipToFrame: clipToFrame, fontPage: currentPage,
                    foregroundGroup: groupWeight ? paint => RenderEffectGroup(OfficeTransform.Identity,
                        foregroundColor.A / 255D, paint) : null, suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
            }
            if (Math.Abs(scale - 1D) > 0.000001D) {
                RenderOpaqueEffectGroupInline(new OfficeTransform(scale, 0D, 0D, 1D, x * (1D - scale), 0D), Paint);
            } else {
                Paint();
            }
            MarkRichFonts(runs);
            pageDirty = true;
        }

        private PdfStandardFont ResolveDrawingTextFont(string? familyName) {
            if (!string.IsNullOrWhiteSpace(familyName) && PdfStandardFontMapper.TryMapFontFamily(familyName, out PdfStandardFont mapped)) {
                return ChooseNormal(mapped);
            }

            return string.IsNullOrWhiteSpace(familyName) ? ChooseNormal(currentOpts.DefaultFont) : PdfStandardFont.Helvetica;
        }

        private static OfficeAlignment MapDrawingTextAlignment(OfficeTextAlignment alignment) => alignment switch {
            OfficeTextAlignment.Center => OfficeAlignment.Center,
            OfficeTextAlignment.Right => OfficeAlignment.Right,
            OfficeTextAlignment.Justify => OfficeAlignment.Justify,
            _ => OfficeAlignment.Left
        };

        private static PdfTextBaseline MapDrawingTextBaseline(OfficeTextBaseline baseline) => baseline switch {
            OfficeTextBaseline.Superscript => PdfTextBaseline.Superscript,
            OfficeTextBaseline.Subscript => PdfTextBaseline.Subscript,
            _ => PdfTextBaseline.Normal
        };

        private static string StackTextElements(string value) {
            var builder = new StringBuilder(value.Length * 2);
            TextElementEnumerator enumerator = StringInfo.GetTextElementEnumerator(value);
            while (enumerator.MoveNext()) {
                string element = enumerator.GetTextElement();
                if (element == "\r") continue;
                if (builder.Length > 0 && builder[builder.Length - 1] != '\n' && element != "\n") builder.Append('\n');
                builder.Append(element);
            }

            return builder.ToString();
        }

    }
}
