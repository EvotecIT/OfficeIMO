using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        internal static double? MeasureTextBoxContentHeight(PowerPointTextBox textBox,
            CancellationToken cancellationToken) {
            if (!textBox.TryGetExportBoundsPoints(out _, out _, out double width, out _)) width = textBox.Width.ToPoints();
            width = width
                - TextInset(textBox, "lIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints)
                - TextInset(textBox, "rIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints);
            if (width <= 0D) return null;

            OfficeXmlNode colors = textBox.OwnerSlide == null ? default : GetSlideColorScheme(textBox.OwnerSlide);
            var paragraphs = CreateTextBoxParagraphDrawings(textBox, textBox.Paragraphs,
                new PowerPointParagraphNumberingState(), width, PowerPointShapeBoundsMapping.Identity,
                colors, MeasureForFitting, defaultFontFamily: null, cancellationToken: cancellationToken);
            if (paragraphs.Count == 0 || paragraphs.Any(paragraph => paragraph.Clipped)) return null;

            PowerPointParagraphDrawing last = paragraphs[paragraphs.Count - 1];
            double lastFontSize = last.RichRuns.Count == 0 ? last.Font.Size : last.RichRuns.Max(run => run.FontSize.ToPoints());
            // Tight leading advances consecutive lines. The final line still needs
            // its normal line box when measuring a shape's natural height.
            double naturalLineHeight = lastFontSize * OfficeDrawingTextLayout.ResolveLineHeightFactor(null, lastFontSize);
            double flowHeight = paragraphs.Sum(paragraph => paragraph.TotalHeight)
                + Math.Max(0D, naturalLineHeight - last.LineHeight);
            double height = Math.Max(flowHeight, PlaceParagraphs(paragraphs, default, 0D).PaintedBottom);
            return TextInset(textBox, "tIns", PowerPointTextDefaults.DefaultVerticalInsetPoints)
                + height + TextInset(textBox, "bIns", PowerPointTextDefaults.DefaultVerticalInsetPoints);
        }

        /// <summary>
        /// The share of its size that text shows which has to shrink to fit its frame but has no stored scale. It is 1 when the text
        /// fits, and when smaller letters do not make it fit, as with line spacing in points.
        /// </summary>
        internal static double MeasureShrinkScale(PowerPointTextBox textBox, double lineReduction, bool inSteps = false) {
            if (!textBox.TryGetExportBoundsPoints(out _, out _, out double width, out double height)
                || string.IsNullOrEmpty(ResolvePowerPointDisplayText(textBox))) return 1D;
            PowerPointShapePaintContext context = CreatePaintContext(textBox, 0D, 0D, new List<OfficeDiagnostic>(), _ => null, default);
            var area = ResolveTextArea(textBox, width * context.ScaleX, height * context.ScaleY, context.ScaleX, context.ScaleY, out bool singleLine);
            double textWidth = area.Width - TextInset(textBox, "lIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints)
                - TextInset(textBox, "rIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints);
            double textHeight = area.Height - TextInset(textBox, "tIns", PowerPointTextDefaults.DefaultVerticalInsetPoints)
                - TextInset(textBox, "bIns", PowerPointTextDefaults.DefaultVerticalInsetPoints);
            if (!(textWidth > 0D && textHeight > 0D)) return 1D;
            if (TextTurn(textBox) != 0D) (textWidth, textHeight) = (textHeight, textWidth);
            bool wrap = !singleLine && PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "wrap") != "none";
            PowerPointTextColumns columns = ResolveTextColumns(textBox, textWidth, wrap);
            List<PowerPointParagraph> paragraphs = textBox.Paragraphs.ToList();
            PowerPointEffectiveParagraphStyle[] styles = ResolveParagraphStyles(textBox, paragraphs);
            OfficeXmlNode colors = textBox.OwnerSlide == null ? default : GetSlideColorScheme(textBox.OwnerSlide);
            List<PowerPointParagraphDrawing> full = Measure(1D);
            double fitting = ResolveFitScale(Measure, full, columns, textHeight, default);
            // The size is stored for good, so text stays large enough to read and edit.
            if (fitting >= 1D || !TextBoxFlowFits(Measure(fitting), columns, textHeight)) return 1D;
            if (!inSteps) return Math.Max(0.25D, fitting);

            // PowerPoint scales in steps and draws whole point sizes, so 13.5 points take the room of 14.
            double[] sizes = full.SelectMany(paragraph => paragraph.RichRuns).Select(run => run.FontSize.ToPoints()).DefaultIfEmpty(full[0].Font.Size).Distinct().ToArray();
            int step = (int)Math.Floor(fitting * 40D + 0.0001D);
            while (step > 10 && !TextBoxFlowFits(Measure(Drawn(step / 40D)), columns, textHeight)) step--;
            return Math.Max(10, step) / 40D;

            double Drawn(double scale) => sizes.Max(size => Math.Max(scale, Math.Floor(size * scale + 0.5D) / size));

            List<PowerPointParagraphDrawing> Measure(double scale) => CreateTextBoxParagraphDrawings(textBox, paragraphs,
                new PowerPointParagraphNumberingState(), columns.Width, PowerPointShapeBoundsMapping.Identity, colors, MeasureForFitting, null,
                scale, lineReduction, wrap, default, styles);
        }

        // What is stored is shown with the real font, which this machine may lack or replace with a narrower one, so the wider estimate counts.
        private static double MeasureForFitting(string? text, double size, string? family, OfficeFontStyle style) =>
            PowerPointTextMeasure.Width(text ?? string.Empty, size, family ?? string.Empty, (style & OfficeFontStyle.Bold) != 0);

        private static double ResolveFitScale(Func<double, List<PowerPointParagraphDrawing>> measure, List<PowerPointParagraphDrawing> full,
            PowerPointTextColumns columns, double height, CancellationToken cancellationToken) {
            double maximumFontSize = full.Max(paragraph => paragraph.RichRuns.Count == 0
                ? paragraph.Font.Size : paragraph.RichRuns.Max(run => run.FontSize.ToPoints()));
            return OfficeTextLayoutEngine.ResolveFrameFitScale(Math.Min(1D, 1D / maximumFontSize),
                scale => TextBoxFlowFits(measure(scale), columns, height), cancellationToken);
        }

        /// <summary>
        /// Applies DrawingML fitting before placement. Fixed frames retain overflowing
        /// paragraphs; shape fitting grows only the exported frame, without editing the deck.
        /// Text keeps its size and margins in a group that is stretched, as PowerPoint draws it.
        /// </summary>
        private static OfficeDrawing CreateFittedTextBoxDrawing(PowerPointTextBox textBox, double width, double height,
            List<OfficeDiagnostic> diagnostics, OfficeXmlNode colors,
            Func<string?, double, string?, OfficeFontStyle, double> measure, string? defaultFontFamily,
            CancellationToken cancellationToken = default, double scaleX = 1D, double scaleY = 1D, PowerPointShapePaintContext? context = null,
            OfficeFontFaceCollection? fonts = null, Func<IEnumerable<OfficeRichTextRun>, OfficeDrawing, bool>? applyEffectFonts = null) {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrEmpty(ResolvePowerPointDisplayText(textBox))) return new OfficeDrawing(width, height);

            ReportCharacterSpacing(textBox, diagnostics, cancellationToken);
            AddSmallCapsApproximationDiagnosticIfNeeded(textBox, diagnostics);
            AddWavyDoubleUnderlineApproximationDiagnosticIfNeeded(textBox, diagnostics);
            AddBaselineApproximationDiagnosticIfNeeded(textBox, diagnostics);
            ReportTextWarp(textBox, diagnostics);
            ReportStackedText(textBox, diagnostics);

            double marginLeft = TextInset(textBox, "lIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints);
            double marginRight = TextInset(textBox, "rIns", PowerPointTextDefaults.DefaultHorizontalInsetPoints);
            double marginTop = TextInset(textBox, "tIns", PowerPointTextDefaults.DefaultVerticalInsetPoints);
            double marginBottom = TextInset(textBox, "bIns", PowerPointTextDefaults.DefaultVerticalInsetPoints);
            // Text turns with its shape but never reads backwards: one flip in the shape and its groups together is undone here.
            bool mirrored = IsMirrored(textBox);
            var area = ResolveTextArea(textBox, width, height, scaleX, scaleY, out bool singleLine);
            double areaLeft = mirrored ? width - area.X - area.Width : area.X;
            bool wrap = !singleLine && PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "wrap") != "none";
            if (marginLeft + marginRight >= area.Width || marginTop + marginBottom >= area.Height) {
                double horizontalScale = Math.Min(1D, area.Width * 0.99D / Math.Max(0.01D, marginLeft + marginRight));
                double verticalScale = Math.Min(1D, area.Height * 0.99D / Math.Max(0.01D, marginTop + marginBottom));
                marginLeft *= horizontalScale; marginRight *= horizontalScale;
                marginTop *= verticalScale; marginBottom *= verticalScale;
                diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                    "powerpoint-text-padding", "Reduced PowerPoint text box margins because they leave no renderable text area.",
                    DescribeShape(textBox), OfficeConversionLossKind.Approximation));
            }
            double textWidth = area.Width - marginLeft - marginRight;
            double textHeight = area.Height - marginTop - marginBottom;
            double turn = TextTurn(textBox);
            if (turn != 0D) (textWidth, textHeight) = (textHeight, textWidth);
            PowerPointTextColumns columns = ResolveTextColumns(textBox, textWidth, wrap);
            double insetLeft = marginLeft, insetRight = marginRight, insetTop = marginTop, insetBottom = marginBottom;
            marginLeft += areaLeft;
            marginRight += width - areaLeft - area.Width;
            marginTop += area.Y;
            marginBottom += height - area.Y - area.Height;
            List<PowerPointParagraph> paragraphs = textBox.Paragraphs.ToList();
            PowerPointEffectiveParagraphStyle[] styles = ResolveParagraphStyles(textBox, paragraphs);
            OfficeXmlNode autoFit = PowerPointEffectiveRunStyleResolver.ResolveAutoFit(textBox, out bool inheritedAutoFit);
            bool shrinks = autoFit.Is(D, "normAutofit");
            PowerPointTextAutoFitOptions? options = shrinks
                ? PowerPointTextAutoFitOptions.FromOpenXmlValues(autoFit.Int32Attribute("fontScale"), autoFit.Int32Attribute("lnSpcReduction")) : null;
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
                new PowerPointParagraphNumberingState(), columns.Width, PowerPointShapeBoundsMapping.Identity, colors, MeasureText, defaultFontFamily,
                scale, reduction, wrap, cancellationToken, styles);
            List<PowerPointParagraphDrawing> measured = Measure(fontScale);
            // PowerPoint shows text at its full size until it has stored a scale. Only a shape's own setting asks for one here.
            if (shrinks && !inheritedAutoFit && options?.FontScalePercent == null) {
                fontScale = ResolveFitScale(Measure, measured, columns, textHeight, cancellationToken);
                measured = Measure(fontScale);
            }

            PowerPointTextFlow flow = PlaceParagraphs(measured, columns, textHeight);
            // Only level text in one column makes its shape taller here.
            bool growsShape = textBox.TextAutoFit == PowerPointTextAutoFit.Shape && turn == 0D && columns.Count == 1;
            if (growsShape) {
                // The text area of a shape such as an ellipse is a share of its height, so it gains less than the shape grows.
                // One such as a rounded rectangle becomes narrower too, and its text can then need more lines.
                double share = 1D;
                for (int step = 0; step < 8 && share > 0.01D; step++) {
                    double missing = insetTop + Math.Max(flow.Height, flow.PaintedBottom) + insetBottom - area.Height;
                    if (missing <= 0.001D) break;
                    double grow = missing / share, before = area.Height;
                    height += grow;
                    area = ResolveTextArea(textBox, width, height, scaleX, scaleY, out _);
                    share = (area.Height - before) / grow;
                    double remaining = area.Width - insetLeft - insetRight;
                    if (Math.Abs(remaining - textWidth) <= 0.001D || remaining <= 0D) continue;
                    textWidth = remaining;
                    columns = new PowerPointTextColumns(1, textWidth, 0D);
                    areaLeft = mirrored ? width - area.X - area.Width : area.X;
                    marginLeft = insetLeft + areaLeft;
                    marginRight = insetRight + width - areaLeft - area.Width;
                    measured = Measure(fontScale);
                    flow = PlaceParagraphs(measured, columns, textHeight);
                }
                marginTop = insetTop + area.Y;
                marginBottom = insetBottom + height - area.Y - area.Height;
                textHeight = area.Height - insetTop - insetBottom;
                if (!wrap) {
                    width = Math.Max(width, marginLeft + measured.Max(paragraph => paragraph.MeasuredWidth) + marginRight);
                    textWidth = width - marginLeft - marginRight;
                    columns = new PowerPointTextColumns(1, textWidth, 0D);
                }
            }
            bool exceedsFrame = flow.PaintedBottom > textHeight + 0.001D ||
                measured.Any(paragraph => paragraph.HasContent && paragraph.MeasuredWidth > columns.Width + 0.001D);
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

            // Turned text is laid out level around the middle of the shape and then turned around it.
            double textLeft = marginLeft, textTop = marginTop;
            if (turn != 0D) {
                double acrossX = (marginLeft - marginRight) / 2D, acrossY = (marginTop - marginBottom) / 2D, quarter = turn > 0D ? 1D : -1D;
                textLeft = (width - textWidth) / 2D + acrossY * quarter;
                textTop = (height - textHeight) / 2D - acrossX * quarter;
            }

            // Text that is too tall keeps its anchor, so centered text grows past both edges.
            double firstY = textTop + TextAnchor(textBox) switch {
                OfficeTextVerticalAlignment.Center => (textHeight - flow.Height) / 2D,
                OfficeTextVerticalAlignment.Bottom => textHeight - flow.Height,
                _ => 0D
            };
            double centerX = width / 2D, centerY = height / 2D;
            bool flipsX = textBox.HorizontalFlip == true != mirrored, flipsY = textBox.VerticalFlip == true;
            // One flip reverses the direction of the turn that comes before it.
            var frameTransform = new OfficeImageFrameTransform((textBox.Rotation ?? 0D) + (flipsX != flipsY ? -turn : turn), centerX, centerY, flipsX, flipsY);
            // Paragraphs without effects are placed on their own, so they and their fonts have no part in those of the others.
            static bool HasEffects(PowerPointParagraphDrawing paragraph) => paragraph.RichRuns.Any(run => run.Paint != null) || paragraph.Label?.Run.Paint != null;
            List<OfficeRichTextRun> effectRuns = measured.Where(HasEffects)
                .SelectMany(paragraph => paragraph.Label == null ? paragraph.RichRuns : paragraph.RichRuns.Prepend(paragraph.Label.Run)).ToList();
            return AddTextPaint(LayOut, effectRuns, applyEffectFonts == null || effectRuns.Count == 0 || applyEffectFonts(effectRuns, new OfficeDrawing(1D, 1D)), textBox, width, height, frameTransform, textBox.Rotation ?? 0D,
                context ?? new PowerPointShapePaintContext(diagnostics, _ => null) { ScaleX = scaleX, ScaleY = scaleY, CancellationToken = cancellationToken });

            // Places the text, with other colors for its runs when there are any. Text that only gives its shape to an effect has no
            // highlight, and takes the fonts of the document, which the document itself does for shown text.
            OfficeDrawing LayOut(Func<OfficeRichTextRun, OfficeColor?>? recolor, OfficeImageFrameTransform? transform, bool forEffect) {
                var drawing = new OfficeDrawing(width, height);
                if (fonts != null) drawing.Fonts.AddRange(fonts);
                if (forEffect) applyEffectFonts?.Invoke(effectRuns, drawing);
                foreach ((PowerPointParagraphDrawing paragraph, double x, double y) in flow.Paragraphs) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (paragraph.HasContent && (!forEffect || HasEffects(paragraph))) {
                        IReadOnlyList<OfficeRichTextRun> runs = recolor == null ? paragraph.RichRuns : paragraph.RichRuns.Select(run => WithTextColor(run, recolor(run), !forEffect)).ToList();
                        OfficeTextParagraphLabel? label = recolor == null || paragraph.Label == null ? paragraph.Label
                            : paragraph.Label.WithRun(WithTextColor(paragraph.Label.Run, recolor(paragraph.Label.Run), !forEffect));
                        // Leading advances the next origin. It must not clip the current glyphs.
                        double renderHeight = Math.Max(paragraph.Height, paragraph.PaintedHeight) + 0.01D;
                        double renderWidth = (wrap ? Math.Max(columns.Width, paragraph.MeasuredWidth) : columns.Width) + 0.000001D;
                        var content = new OfficeDrawing(renderWidth, renderHeight);
                        if (paragraph.LineSpacing is OfficeLineSpacing lineSpacing) {
                            // Keep the measured leading across every visual line.
                            // Unwrapped text may overhang its authored alignment anchor.
                            content.AddRichTextParagraphs(new[] { CreateRenderedParagraph(runs, label,
                                paragraph.Alignment, lineSpacing, paragraph.Indent, paragraph.Continues) },
                                0D, 0D, renderWidth, renderHeight, wrapText: wrap);
                        } else if (paragraph.RichRuns.Count > 0) {
                            content.AddRichText(runs, 0D, 0D, renderWidth, renderHeight, paragraph.Alignment,
                                paragraph.LineHeight, paragraphIndent: paragraph.Indent);
                        } else if (recolor == null || recolor(new OfficeRichTextRun(paragraph.Text, OfficeLength.Points(paragraph.Font.Size), paragraph.Color)) != null) {
                            content.AddText(paragraph.Text, 0D, 0D, renderWidth, renderHeight, paragraph.Font,
                                paragraph.Color, paragraph.Alignment, paragraph.LineHeight, wrapText: true, paragraphIndent: paragraph.Indent);
                        }
                        // Flatten rather than wrap in a shape-sized clip; overflow stays visible on the slide.
                        drawing.AddDrawingForClippedRendering(content, textLeft + x, firstY + y,
                            transform);
                    }
                }
                return drawing;
            }
        }

        private static bool IsMirrored(PowerPointShape shape) {
            bool mirrored = shape.HorizontalFlip == true != (shape.VerticalFlip == true);
            for (OfficeXmlNode group = shape.XmlElement.Parent; !group.IsNone; group = group.Parent) {
                if (!group.Is(Pml, "grpSp")) continue;
                OfficeXmlNode transform = PowerPointGroupGeometry.FindTransform(group);
                mirrored ^= transform.BooleanAttribute("flipH") == true != (transform.BooleanAttribute("flipV") == true);
            }
            return mirrored;
        }

        // Body settings the shape leaves out come from its layout or master placeholder.
        private static double TextInset(PowerPointTextBox textBox, string attribute, double defaultPoints) =>
            int.TryParse(PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, attribute), System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out int emus) ? OfficeLength.Emus(emus).ToPoints() : defaultPoints;

        private static OfficeTextVerticalAlignment? TextAnchor(PowerPointTextBox textBox) =>
            PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "anchor") is { } token
                && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out OfficeTextVerticalAlignment anchor) ? anchor : null;

        private static List<OfficeRichTextRun> ScaleTextBoxRuns(IReadOnlyList<OfficeRichTextRun> runs, double scale,
            CancellationToken cancellationToken = default) {
            var scaled = new List<OfficeRichTextRun>(runs.Count);
            foreach (OfficeRichTextRun run in runs) {
                cancellationToken.ThrowIfCancellationRequested();
                scaled.Add(CopyRun(run, run.Text, run.FontSize.ToPoints() * scale, run.Color, keepsHighlight: true));
            }
            return scaled;
        }
    }
}
