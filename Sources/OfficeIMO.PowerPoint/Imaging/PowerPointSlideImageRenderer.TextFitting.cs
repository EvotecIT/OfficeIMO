using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        internal static double? MeasureTextBoxContentHeight(PowerPointTextBox textBox,
            CancellationToken cancellationToken) {
            double width = textBox.Width.ToPoints()
                - TextInset(textBox, "lIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints)
                - TextInset(textBox, "rIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints);
            if (width <= 0D) return null;

            var metrics = OfficeDrawingTextLayout.CreateMetrics((OfficeFontFaceCollection?)null);
            OfficeXmlNode colors = textBox.OwnerSlide == null ? default : GetSlideColorScheme(textBox.OwnerSlide);
            var paragraphs = CreateTextBoxParagraphDrawings(textBox, textBox.Paragraphs,
                new PowerPointParagraphNumberingState(), width, PowerPointShapeBoundsMapping.Identity,
                colors, metrics.MeasureText, defaultFontFamily: null, cancellationToken: cancellationToken);
            if (paragraphs.Count == 0 || paragraphs.Any(paragraph => paragraph.Clipped)) return null;

            PowerPointParagraphDrawing last = paragraphs[paragraphs.Count - 1];
            double lastFontSize = last.RichRuns.Count == 0 ? last.Font.Size : last.RichRuns.Max(run => run.FontSize.ToPoints());
            // Tight leading advances consecutive lines. The final line still needs
            // its normal line box when measuring a shape's natural height.
            double naturalLineHeight = lastFontSize * OfficeDrawingTextLayout.ResolveLineHeightFactor(null, lastFontSize);
            double flowHeight = paragraphs.Sum(paragraph => paragraph.TotalHeight)
                + Math.Max(0D, naturalLineHeight - last.LineHeight);
            double height = Math.Max(flowHeight, TextBoxPaintedBottom(paragraphs));
            return TextInset(textBox, "tIns", PowerPointTextDefaults.DefaultVerticalInsetPoints)
                + height + TextInset(textBox, "bIns", PowerPointTextDefaults.DefaultVerticalInsetPoints);
        }

        /// <summary>
        /// Applies DrawingML fitting before placement. Fixed frames retain overflowing
        /// paragraphs; shape fitting grows only the exported frame, without editing the deck.
        /// </summary>
        private static OfficeDrawing CreateFittedTextBoxDrawing(PowerPointTextBox textBox, double width, double height,
            List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping, OfficeXmlNode colors,
            Func<string?, double, string?, OfficeFontStyle, double> measure, string? defaultFontFamily,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrEmpty(ResolvePowerPointDisplayText(textBox))) return new OfficeDrawing(width, height);

            ReportCharacterSpacing(textBox, diagnostics, cancellationToken);
            AddSmallCapsApproximationDiagnosticIfNeeded(textBox, diagnostics);
            AddWavyDoubleUnderlineApproximationDiagnosticIfNeeded(textBox, diagnostics);
            AddBaselineApproximationDiagnosticIfNeeded(textBox, diagnostics);

            double marginLeft = mapping.MapHorizontalLength(TextInset(textBox, "lIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints));
            double marginRight = mapping.MapHorizontalLength(TextInset(textBox, "rIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints));
            double marginTop = mapping.MapVerticalLength(TextInset(textBox, "tIns", PowerPointTextDefaults.DefaultVerticalInsetPoints));
            double marginBottom = mapping.MapVerticalLength(TextInset(textBox, "bIns", PowerPointTextDefaults.DefaultVerticalInsetPoints));
            if (marginLeft + marginRight >= width || marginTop + marginBottom >= height) {
                double horizontalScale = Math.Min(1D, width * 0.99D / Math.Max(0.01D, marginLeft + marginRight));
                double verticalScale = Math.Min(1D, height * 0.99D / Math.Max(0.01D, marginTop + marginBottom));
                marginLeft *= horizontalScale; marginRight *= horizontalScale;
                marginTop *= verticalScale; marginBottom *= verticalScale;
                diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                    "powerpoint-text-padding", "Reduced PowerPoint text box margins because they leave no renderable text area.",
                    DescribeShape(textBox), OfficeConversionLossKind.Approximation));
            }
            double textWidth = width - marginLeft - marginRight;
            double textHeight = height - marginTop - marginBottom;
            bool wrap = PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "wrap") != "none";
            List<PowerPointParagraph> paragraphs = textBox.Paragraphs.ToList();
            PowerPointEffectiveParagraphStyle[] styles = ResolveParagraphStyles(textBox, paragraphs);
            PowerPointTextAutoFitOptions? options = textBox.TextAutoFit == PowerPointTextAutoFit.Normal
                ? textBox.TextAutoFitOptions : null;
            double fontScale = options?.FontScalePercent / 100D ?? 1D;
            double reduction = options?.LineSpaceReductionPercent / 100D ?? 0D;
            // Drawing fonts must remain positive, including an authored zero scale.
            if (fontScale <= 0D) {
                fontScale = 0.001D;
                diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                    "powerpoint-text-scale-approximated", "Approximated a zero text font scale with a positive rendering size.",
                    DescribeShape(textBox), OfficeConversionLossKind.Approximation));
            }

            double MeasureText(string? text, double size, string? family, OfficeFontStyle style) {
                cancellationToken.ThrowIfCancellationRequested();
                return measure(text, size, family, style);
            }
            List<PowerPointParagraphDrawing> Measure(double scale) => CreateTextBoxParagraphDrawings(textBox, paragraphs,
                new PowerPointParagraphNumberingState(), textWidth, mapping, colors, MeasureText, defaultFontFamily,
                scale, reduction, wrap, cancellationToken, styles);
            List<PowerPointParagraphDrawing> measured = Measure(fontScale);
            if (textBox.TextAutoFit == PowerPointTextAutoFit.Normal && options?.FontScalePercent == null) {
                double maximumFontSize = measured.Max(paragraph => paragraph.RichRuns.Count == 0
                    ? paragraph.Font.Size : paragraph.RichRuns.Max(run => run.FontSize.ToPoints()));
                fontScale = OfficeTextLayoutEngine.ResolveFrameFitScale(Math.Min(1D, 1D / maximumFontSize),
                    scale => TextBoxFlowFits(Measure(scale), textWidth, textHeight), cancellationToken);
                measured = Measure(fontScale);
            }

            double flowHeight = measured.Sum(paragraph => paragraph.TotalHeight);
            double paintedBottom = TextBoxPaintedBottom(measured);
            bool growsShape = textBox.TextAutoFit == PowerPointTextAutoFit.Shape;
            if (growsShape) {
                height = Math.Max(height, marginTop + Math.Max(flowHeight, paintedBottom) + marginBottom);
                textHeight = height - marginTop - marginBottom;
                if (!wrap) {
                    width = Math.Max(width, marginLeft + measured.Max(paragraph => paragraph.MeasuredWidth) + marginRight);
                    textWidth = width - marginLeft - marginRight;
                }
            }
            bool exceedsFrame = paintedBottom > textHeight + 0.001D ||
                measured.Any(paragraph => paragraph.HasContent && paragraph.MeasuredWidth > textWidth + 0.001D);
            if (exceedsFrame) {
                diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                    "powerpoint-text-overflow", "PowerPoint text exceeds the text frame and is rendered beyond its boundary without truncation.",
                    DescribeShape(textBox), OfficeConversionLossKind.None));
            }
            if (measured.Any(paragraph => paragraph.Clipped)) {
                diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                    "powerpoint-text-layout-limit", "PowerPoint text exceeded the shared text layout safety limits; some content could not be laid out.",
                    DescribeShape(textBox), OfficeConversionLossKind.Omission));
            }

            var drawing = new OfficeDrawing(width, height);
            double currentY = marginTop + ResolveTextBoxVerticalOffset(TextAnchor(textBox), textHeight, flowHeight);
            double centerX = width / 2D, centerY = height / 2D;
            foreach (PowerPointParagraphDrawing paragraph in measured) {
                cancellationToken.ThrowIfCancellationRequested();
                currentY += paragraph.SpaceBefore;
                if (paragraph.HasContent) {
                    // Leading advances the next origin. It must not clip the current glyphs.
                    double renderHeight = Math.Max(paragraph.Height, paragraph.PaintedHeight) + 0.01D;
                    double renderWidth = (wrap ? Math.Max(textWidth, paragraph.MeasuredWidth) : textWidth) + 0.000001D;
                    var content = new OfficeDrawing(renderWidth, renderHeight);
                    if (!wrap || paragraph.AbsoluteLineHeight || paragraph.Label != null) {
                        // Keep fixed point leading exact across every visual line.
                        // Unwrapped text may overhang its authored alignment anchor.
                        content.AddRichTextParagraphs(new[] { CreateRenderedParagraph(paragraph.RichRuns, paragraph.Label,
                            paragraph.Alignment, paragraph.LineHeight, paragraph.Indent) },
                            0D, 0D, renderWidth, renderHeight, wrapText: wrap);
                    } else if (paragraph.RichRuns.Count > 0) {
                        content.AddRichText(paragraph.RichRuns, 0D, 0D, renderWidth, renderHeight, paragraph.Alignment,
                            paragraph.LineHeight, paragraphIndent: paragraph.Indent);
                    } else {
                        content.AddText(paragraph.Text, 0D, 0D, renderWidth, renderHeight, paragraph.Font,
                            paragraph.Color, paragraph.Alignment, paragraph.LineHeight, wrapText: true, paragraphIndent: paragraph.Indent);
                    }
                    // Flatten rather than wrap in a shape-sized clip; overflow stays visible on the slide.
                    drawing.AddDrawingForClippedRendering(content, marginLeft, currentY,
                        new OfficeImageFrameTransform(textBox.Rotation ?? 0D, centerX, centerY,
                            textBox.HorizontalFlip == true, textBox.VerticalFlip == true));
                }
                currentY += paragraph.Height + paragraph.SpaceAfter;
            }
            return drawing;
        }

        // Body settings the shape leaves out come from its layout or master placeholder.
        private static double TextInset(PowerPointTextBox textBox, string attribute, double defaultPoints) =>
            int.TryParse(PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, attribute), System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out int emus) ? OfficeLength.Emus(emus).ToPoints() : defaultPoints;

        private static OfficeTextVerticalAlignment? TextAnchor(PowerPointTextBox textBox) =>
            PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "anchor") is { } token
                && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out OfficeTextVerticalAlignment anchor) ? anchor : null;

        private static bool TextBoxFlowFits(IReadOnlyList<PowerPointParagraphDrawing> paragraphs, double width, double height) =>
            paragraphs.Sum(paragraph => paragraph.TotalHeight) <= height + 0.001D &&
            TextBoxPaintedBottom(paragraphs) <= height + 0.001D &&
            paragraphs.All(paragraph => !paragraph.Clipped && paragraph.MeasuredWidth <= width + 0.001D);

        private static double TextBoxPaintedBottom(IReadOnlyList<PowerPointParagraphDrawing> paragraphs) {
            double currentY = 0D, bottom = 0D;
            foreach (PowerPointParagraphDrawing paragraph in paragraphs) {
                currentY += paragraph.SpaceBefore;
                // Full leading advances the next paragraph; its unused trailing
                // area does not make the last visible glyph exceed the frame.
                if (paragraph.HasContent) bottom = Math.Max(bottom, currentY + paragraph.PaintedHeight);
                currentY += paragraph.Height + paragraph.SpaceAfter;
            }
            return bottom;
        }

        private static List<OfficeRichTextRun> ScaleTextBoxRuns(IReadOnlyList<OfficeRichTextRun> runs, double scale,
            CancellationToken cancellationToken = default) {
            var scaled = new List<OfficeRichTextRun>(runs.Count);
            foreach (OfficeRichTextRun run in runs) {
                cancellationToken.ThrowIfCancellationRequested();
                scaled.Add(new OfficeRichTextRun(run.Text, OfficeLength.Points(run.FontSize.ToPoints() * scale), run.Color, run.Bold, run.Italic,
                    run.Underline, run.FontFamily, run.Strikethrough, run.BackgroundColor, run.UnderlineStyle,
                    run.StrikethroughStyle, run.Baseline, run.ParagraphIndent) {
                    LinkUri = run.LinkUri, LinkDestinationName = run.LinkDestinationName
                });
            }
            return scaled;
        }
    }
}
