namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static void GetPageTextVerticalBoundsOrBaseline(
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs,
        PdfStandardFont baseFont,
        double defaultFontSize,
        PdfCreateOptions options,
        double firstBaseline,
        out double bottom,
        out double top) {
        if (!TryGetPageTextVerticalBounds(runs, baseFont, defaultFontSize, options, firstBaseline, out bottom, out top)) {
            bottom = firstBaseline;
            top = firstBaseline;
        }
    }

    private static bool TryGetPageTextVerticalBounds(
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs,
        PdfStandardFont baseFont,
        double defaultFontSize,
        PdfCreateOptions options,
        double firstBaseline,
        out double bottom,
        out double top) {
        var lines = BuildPageTextLineRuns(runs);
        double[] baselines = BuildPageTextLineBaselines(runs, lines, firstBaseline, defaultFontSize, options);
        bottom = double.PositiveInfinity;
        top = double.NegativeInfinity;

        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            foreach (PdfTextRun run in lines[lineIndex]) {
                if (string.IsNullOrEmpty(run.Text)) {
                    continue;
                }

                PdfStandardFont runFont = ResolvePageTextRunFont(run, baseFont);
                PdfNamedFontFace? namedFont = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace resolvedNamedFont)
                    ? resolvedNamedFont
                    : null;
                double requestedFontSize = (run.FontSize?.ToPoints()) ?? defaultFontSize;
                double effectiveFontSize = EffectiveRichFontSize(requestedFontSize, run.Baseline);
                double textRise = TextRiseForBaseline(requestedFontSize, run.Baseline) + run.BaselineShift;
                double runBaseline = baselines[lineIndex] + textRise;
                double ascender = GetAscenderForOptions(runFont, namedFont, effectiveFontSize, options);
                double descender = GetDescenderForOptions(runFont, namedFont, effectiveFontSize, options);
                double runBottom = runBaseline - descender;
                double runTop = runBaseline + ascender;
                double width = MeasureRichText(run.Text, runFont, namedFont, requestedFontSize, run.Baseline, options, run.FeatureSettings, run.HorizontalTextScaling, (run.CharacterSpacing.ToPoints()));
                if (width > 0D && run.BackgroundColor.HasValue) {
                    double paddingY = System.Math.Max(0.35D, effectiveFontSize * 0.04D);
                    runBottom -= paddingY;
                    runTop += paddingY;
                }

                if (width > 0D && (run.Underline || run.Strikethrough)) {
                    double decorationWidth = System.Math.Max(0.45D, effectiveFontSize * 0.055D);
                    if (run.Underline) {
                        (double offset, double thickness) = MeasureTextRule(runFont, namedFont, effectiveFontSize, underline: true, options,
                            -System.Math.Max(0.8D, effectiveFontSize * 0.1D), decorationWidth);
                        IncludeDecorationVerticalBounds(run.UnderlineStyle, runBaseline + offset, thickness, ref runBottom, ref runTop);
                    }

                    if (run.Strikethrough) {
                        (double offset, double thickness) = MeasureTextRule(runFont, namedFont, effectiveFontSize, underline: false, options,
                            effectiveFontSize * 0.28D, decorationWidth);
                        IncludeDecorationVerticalBounds(run.StrikethroughStyle, runBaseline + offset, thickness, ref runBottom, ref runTop);
                    }
                }

                bottom = System.Math.Min(bottom, runBottom);
                top = System.Math.Max(top, runTop);
            }
        }

        return !double.IsPositiveInfinity(bottom) && !double.IsNegativeInfinity(top);
    }

    private static void IncludeDecorationVerticalBounds(OfficeIMO.OfficeTextDecorationStyle style, double y, double width, ref double bottom, ref double top) {
        double extra = width / 2D;
        if (style == OfficeIMO.OfficeTextDecorationStyle.Double) {
            extra += Math.Max(width * 1.8D, 0.8D) / 2D;
        } else if (style == OfficeIMO.OfficeTextDecorationStyle.Wavy) {
            extra += WavyDecorationAmplitude(width);
        }

        bottom = Math.Min(bottom, y - extra);
        top = Math.Max(top, y + extra);
    }

    /// <summary>The baselines the lines are painted on; the distances between them stay unrounded until each is placed.</summary>
    private static double[] BuildPageTextLineBaselines(
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs,
        System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTextRun>> lines,
        double firstBaseline,
        double defaultFontSize,
        PdfCreateOptions options) {
        var baselines = new double[lines.Count];
        double baseline = firstBaseline;
        System.Collections.Generic.List<(double Above, double Below)>? extents = options.WorksheetRunningLine == null || lines.Count == 1
            ? null : MeasureWorksheetLines(runs, defaultFontSize, options);
        for (int index = 0; index < lines.Count; index++) {
            baselines[index] = SnapTextBaseline(baseline, options);
            if (extents == null) baseline -= GetPageTextLineLeading(lines[index], defaultFontSize);
            else if (index + 1 < lines.Count) baseline -= extents[index].Below + extents[index + 1].Above;
        }

        return baselines;
    }

    private static double GetPageTextLineLeading(System.Collections.Generic.IReadOnlyList<PdfTextRun> line, double defaultFontSize) {
        double leading = defaultFontSize * 1.2D;
        foreach (PdfTextRun run in line) {
            double requestedFontSize = (run.FontSize?.ToPoints()) ?? defaultFontSize;
            leading = Math.Max(leading, EffectiveRichFontSize(requestedFontSize, run.Baseline) * 1.2D);
        }

        return leading;
    }

    private static void AppendPageTextRunDecorations(
        StringBuilder sb,
        System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTextRun>> lines,
        double[] baselines,
        PdfStandardFont baseFont,
        double defaultFontSize,
        global::OfficeIMO.OfficeColor? defaultColor,
        double x,
        PdfCreateOptions options,
        double? lineBoxWidth,
        OfficeAlignment alignment,
        BidiParagraphLine?[] bidiLines) {
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            System.Collections.Generic.IReadOnlyList<PdfTextRun> line = lines[lineIndex];
            RichSeg[] segments = BuildPageTextSegments(line, baseFont, defaultFontSize, options);
            BidiLineLayout? bidiLine = LayoutPageTextBidiLine(segments, bidiLines[lineIndex], options);
            double lineWidth = MeasurePageTextLineRuns(line, segments) + (bidiLine?.WidthAdjustment ?? 0D);
            double dx = lineBoxWidth.HasValue
                ? alignment == OfficeAlignment.Center
                    ? Math.Max(0D, (lineBoxWidth.Value - lineWidth) / 2D)
                    : alignment == OfficeAlignment.Right
                        ? Math.Max(0D, lineBoxWidth.Value - lineWidth)
                        : 0D
                : 0D;
            double cursorX = x + dx;
            for (int runIndex = 0; runIndex < line.Count; runIndex++) {
                PdfTextRun run = line[runIndex];
                string text = run.Text ?? string.Empty;
                if (text.Length == 0) {
                    continue;
                }

                if (bidiLine != null) cursorX = x + dx + bidiLine.VisualX[runIndex];
                else cursorX += run.HorizontalOffset;

                PdfStandardFont runFont = ResolvePageTextRunFont(run, baseFont);
                PdfNamedFontFace? namedFont = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace resolvedNamedFont)
                    ? resolvedNamedFont
                    : null;
                double requestedFontSize = (run.FontSize?.ToPoints()) ?? defaultFontSize;
                double effectiveFontSize = EffectiveRichFontSize(requestedFontSize, run.Baseline);
                double textRise = TextRiseForBaseline(requestedFontSize, run.Baseline) + run.BaselineShift;
                double width = bidiLine?.Widths[runIndex] ?? GetRichSegmentWidth(segments[runIndex]);
                global::OfficeIMO.OfficeColor runColor = ResolvePageTextColor(run.Color ?? defaultColor, options);
                global::OfficeIMO.OfficeColor decorationColor = ResolvePageTextColor(run.DecorationColor ?? run.Color ?? defaultColor, options);

                if (run.BackgroundColor.HasValue && width > 0D) {
                    double ascender = GetAscenderForOptions(runFont, namedFont, effectiveFontSize, options);
                    double descender = GetDescenderForOptions(runFont, namedFont, effectiveFontSize, options);
                    double paddingY = Math.Max(0.35D, effectiveFontSize * 0.04D);
                    new ContentStreamBuilder(sb)
                        .SaveState()
                        .FillColor(run.BackgroundColor.Value)
                        .Rectangle(cursorX, baselines[lineIndex] + textRise - descender - paddingY, width, ascender + descender + (paddingY * 2D))
                        .FillPath()
                        .RestoreState();
                }

                if (width > 0D && (run.Underline || run.Strikethrough)) {
                    double decorationWidth = Math.Max(0.45D, effectiveFontSize * 0.055D);
                    if (run.Underline) {
                        (double offset, double thickness) = MeasureTextRule(runFont, namedFont, effectiveFontSize, underline: true, options,
                            -Math.Max(0.8D, effectiveFontSize * 0.1D), decorationWidth);
                        double underlineY = baselines[lineIndex] + textRise + offset;
                        if (run.UnderlineStyle == OfficeIMO.OfficeTextDecorationStyle.Words) {
                            RichSeg segment = segments[runIndex];
                            PdfTextShowCommand command = bidiLine?.Commands?[runIndex] ?? segment.KerningCommand ?? EncodeTextShowCommand(text,
                                runFont, namedFont, options, run.FeatureSettings, run.TextDirection);
                            VisitRichWordDecorationAdvances(segment, command, options,
                                (start, end) => AppendPageTextDecorationLine(sb, cursorX + start, cursorX + end,
                                    underlineY, thickness, decorationColor, OfficeIMO.OfficeTextDecorationStyle.Single));
                        } else {
                            AppendMeasuredDecoration(underline: true, offset, thickness, run.UnderlineStyle);
                        }
                    }
                    if (run.Strikethrough) {
                        (double offset, double thickness) = MeasureTextRule(runFont, namedFont, effectiveFontSize, underline: false, options,
                            effectiveFontSize * 0.28D, decorationWidth);
                        AppendMeasuredDecoration(underline: false, offset, thickness, run.StrikethroughStyle);
                    }

                    void AppendMeasuredDecoration(bool underline, double offset, double thickness, OfficeIMO.OfficeTextDecorationStyle style) {
                        List<TextRule>? rules = null;
                        AddTextRule(ref rules, cursorX, cursorX + width, baselines[lineIndex] + textRise, offset, thickness, runFont, namedFont, effectiveFontSize,
                            underline, options, decorationColor, style);
                        if (rules == null) return;
                        foreach (TextRule rule in rules) AppendPageTextDecorationLine(sb, rule.X1, rule.X2, rule.Y, rule.Thickness, rule.Color, rule.Style);
                    }
                }

                cursorX += width;
            }
        }
    }

    // A wave reads as a wave at text size only when it is clearly taller than the stroke.
    internal static double WavyDecorationAmplitude(double width) => Math.Max(width * 2.5D, 1.2D);
    internal static double WavyDecorationStep(double width) => Math.Max(width * 6D, 2.8D);

    private static void AppendPageTextDecorationLine(StringBuilder sb, double x1, double x2, double y, double width, global::OfficeIMO.OfficeColor color, OfficeIMO.OfficeTextDecorationStyle style) {
        if (style == OfficeIMO.OfficeTextDecorationStyle.None || x2 <= x1) {
            return;
        }

        if (style == OfficeIMO.OfficeTextDecorationStyle.Double) {
            double separation = Math.Max(width * 1.8D, 0.8D);
            AppendPageTextDecorationLine(sb, x1, x2, y - (separation / 2D), width, color, OfficeIMO.OfficeTextDecorationStyle.Single);
            AppendPageTextDecorationLine(sb, x1, x2, y + (separation / 2D), width, color, OfficeIMO.OfficeTextDecorationStyle.Single);
            return;
        }

        var content = new ContentStreamBuilder(sb)
            .SaveState()
            .StrokeColor(color)
            .LineWidth(width);
        if (style == OfficeIMO.OfficeTextDecorationStyle.Dashed) {
            content.StrokeDash(Math.Max(width * 5D, 2D), Math.Max(width * 3D, 1D));
        } else if (style == OfficeIMO.OfficeTextDecorationStyle.Dotted) {
            content.LineCap(1).StrokeDash(Math.Max(width, 0.5D), Math.Max(width * 3D, 1D));
        }

        if (style == OfficeIMO.OfficeTextDecorationStyle.Wavy) {
            // Round joins keep every zigzag tip inside the amplitude plus half
            // stroke width used by page and drawing paint-bound measurements.
            content.LineJoin(1);
            double step = WavyDecorationStep(width);
            double amplitude = WavyDecorationAmplitude(width);
            content.MoveTo(x1, y);
            double cursor = x1;
            bool raised = true;
            int segmentCount = 0;
            while (cursor < x2) {
                if (++segmentCount > 65536 || cursor + step <= cursor)
                    throw new NotSupportedException("Wavy text decoration exceeds its bounded segment limit.");
                double next = Math.Min(x2, cursor + step);
                content.LineTo(next, y + (raised ? amplitude : -amplitude));
                cursor = next;
                raised = !raised;
            }
        } else {
            content.MoveTo(x1, y).LineTo(x2, y);
        }

        content.StrokePath().RestoreState();
    }
}
