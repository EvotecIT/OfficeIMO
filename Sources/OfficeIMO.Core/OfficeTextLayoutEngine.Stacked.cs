namespace OfficeIMO.Drawing;

internal static partial class OfficeTextLayoutEngine {
    /// <summary>
    /// Lays out text as upright stacked text elements for vertical cell and shape renderers.
    /// </summary>
    /// <param name="text">Text to stack. CR/LF breaks are ignored because each text element becomes its own line.</param>
    /// <param name="fontSize">Initial font size passed to <paramref name="measure"/>.</param>
    /// <param name="maxWidth">Maximum stacked block width.</param>
    /// <param name="maxHeight">Maximum stacked block height.</param>
    /// <param name="lineHeightFactor">Multiplier used to derive line height from font size.</param>
    /// <param name="minimumFontSize">Minimum font size when scaling down to fit.</param>
    /// <param name="measure">Measurement delegate matching <see cref="OfficeRasterCanvas.MeasureText(string?, double)"/>.</param>
    /// <param name="shrinkToFit">Whether the stacked block should reduce font size to fit both width and height.</param>
    /// <returns>A measured text block with one Unicode text element per line.</returns>
    public static OfficeTextBlockLayout LayoutStackedTextBlock(
        string? text,
        double fontSize,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        double minimumFontSize,
        Func<string?, double, double> measure,
        bool shrinkToFit = true) =>
        LayoutStackedTextBlockCore(text, fontSize, maxWidth, maxHeight, lineHeightFactor, minimumFontSize, measure, shrinkToFit, null);

    internal static OfficeTextBlockLayout LayoutStackedTextBlockCore(
        string? text,
        double fontSize,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        double minimumFontSize,
        Func<string?, double, double> measure,
        bool shrinkToFit, Func<string?, double, OfficeTextPaintBounds>? measurePaint) {
        ArgumentNullException.ThrowIfNull(measure);

        string value = NormalizeStackedText(text, out bool inputTruncated);
        double resolvedFontSize = NormalizePositive(fontSize, 1D);
        double minFontSize = Math.Min(resolvedFontSize, Math.Max(1D, NormalizePositive(minimumFontSize, 1D)));
        double lineFactor = NormalizePositive(lineHeightFactor, 1.2D);
        double width = NormalizeNonNegative(maxWidth);
        double height = NormalizeNonNegative(maxHeight);
        if (value.Length == 0) {
            return new OfficeTextBlockLayout(new[] { new OfficeTextLine(string.Empty, 0D) }, resolvedFontSize, RoundLineHeight(resolvedFontSize * lineFactor), 0D, RoundLineHeight(resolvedFontSize * lineFactor));
        }

        IReadOnlyList<string> elements = SplitTextElements(value, out bool elementLimitTruncated);
        if (shrinkToFit) {
            resolvedFontSize = FitStackedFontSize(elements, resolvedFontSize, minFontSize, width, height, lineFactor, measure, measurePaint);
        }

        double lineHeight = RoundLineHeight(resolvedFontSize * lineFactor);
        List<OfficeTextLine> lines = CreateStackedLines(elements, resolvedFontSize, measure);
        OfficeTextBlockLayout layout = ClipTextBlockToHeight(lines, resolvedFontSize, lineHeight, width, height, measure, inputTruncated || elementLimitTruncated);
        return shrinkToFit ? OfficeDrawingTextLayout.IncludePaintedHeight(layout, height, measurePaint) : layout;
    }

    /// <summary>
    /// Lays out styled rich text runs as upright stacked text elements for vertical cell and shape renderers.
    /// </summary>
    /// <param name="runs">Styled text runs.</param>
    /// <param name="maxWidth">Maximum stacked block width.</param>
    /// <param name="maxHeight">Maximum stacked block height.</param>
    /// <param name="lineHeightFactor">Multiplier used with the largest run font size to derive line height.</param>
    /// <param name="measure">Measurement delegate matching <see cref="OfficeRasterCanvas.MeasureText(string?, double)"/>.</param>
    /// <param name="shrinkToFit">Whether the stacked block should reduce font sizes to fit both width and height.</param>
    /// <param name="minimumFontSize">Minimum font size when scaling down to fit.</param>
    /// <returns>A measured rich text block with one Unicode text element per line.</returns>
    public static OfficeRichTextBlockLayout LayoutStackedRichTextBlock(
        IReadOnlyList<OfficeRichTextRun> runs,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        Func<string?, double, double> measure,
        bool shrinkToFit = true,
        double minimumFontSize = 1D) {
        ArgumentNullException.ThrowIfNull(measure);

        return LayoutStackedRichTextBlock(
            runs,
            maxWidth,
            maxHeight,
            lineHeightFactor,
            (text, fontSize, _) => measure(text, fontSize),
            shrinkToFit,
            minimumFontSize);
    }

    /// <summary>
    /// Lays out styled rich text runs as upright stacked text elements for vertical cell and shape renderers.
    /// </summary>
    /// <param name="runs">Styled text runs.</param>
    /// <param name="maxWidth">Maximum stacked block width.</param>
    /// <param name="maxHeight">Maximum stacked block height.</param>
    /// <param name="lineHeightFactor">Multiplier used with the largest run font size to derive line height.</param>
    /// <param name="measure">Measurement delegate matching <see cref="OfficeRasterCanvas.MeasureText(string?, double, string?)"/>.</param>
    /// <param name="shrinkToFit">Whether the stacked block should reduce font sizes to fit both width and height.</param>
    /// <param name="minimumFontSize">Minimum font size when scaling down to fit.</param>
    /// <returns>A measured rich text block with one Unicode text element per line.</returns>
    public static OfficeRichTextBlockLayout LayoutStackedRichTextBlock(
        IReadOnlyList<OfficeRichTextRun> runs,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        Func<string?, double, string?, double> measure,
        bool shrinkToFit = true,
        double minimumFontSize = 1D) =>
        LayoutStackedRichTextBlock(runs, maxWidth, maxHeight, lineHeightFactor, measure, shrinkToFit, minimumFontSize, scale: 1D);

    /// <summary>Lays out stacked rich text whose sizes are document units multiplied by <paramref name="scale"/>.</summary>
    internal static OfficeRichTextBlockLayout LayoutStackedRichTextBlock(
        IReadOnlyList<OfficeRichTextRun> runs,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        Func<string?, double, string?, double> measure,
        bool shrinkToFit,
        double minimumFontSize,
        double scale) {
        ArgumentNullException.ThrowIfNull(runs);

        ArgumentNullException.ThrowIfNull(measure);

        IReadOnlyList<OfficeRichTextRun> normalizedRuns = NormalizeRichTextRuns(runs, out bool inputTruncated);
        IReadOnlyList<OfficeRichTextRun> elements = SplitRichTextElements(normalizedRuns, out bool elementLimitTruncated);
        double width = NormalizeNonNegative(maxWidth);
        double height = NormalizeNonNegative(maxHeight);
        double lineFactor = NormalizePositive(lineHeightFactor, 1.2D);
        if (elements.Count == 0) {
            double lineHeight = RoundLineHeight(lineFactor * scale, scale);
            return new OfficeRichTextBlockLayout(new[] { new OfficeRichTextLine(Array.Empty<OfficeRichTextSegment>(), lineHeight) }, lineHeight, 0D, lineHeight, inputTruncated);
        }

        if (shrinkToFit) {
            elements = FitStackedRichTextRuns(elements, width, height, lineFactor, minimumFontSize, measure, scale);
        }

        double maxFontSize = ResolveMaxRichTextEffectiveFontSize(elements);
        double resolvedLineHeight = RoundLineHeight(maxFontSize * lineFactor, scale);
        List<OfficeRichTextLine> lines = CreateStackedRichTextLines(elements, measure, resolvedLineHeight);
        OfficeRichTextBlockLayout layout = ClipStackedRichTextBlockToHeight(lines, resolvedLineHeight, width, height, measure, inputTruncated || elementLimitTruncated);
        return shrinkToFit ? OfficeDrawingTextLayout.IncludePaintedHeight(layout, height) : layout;
    }

    private static double FitStackedFontSize(
        IReadOnlyList<string> elements,
        double fontSize,
        double minimumFontSize,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        Func<string?, double, double> measure, Func<string?, double, OfficeTextPaintBounds>? measurePaint) {
        if (StackedFits(elements, fontSize, maxWidth, maxHeight, lineHeightFactor, measure, measurePaint)) {
            return fontSize;
        }

        if (!StackedFits(elements, minimumFontSize, maxWidth, maxHeight, lineHeightFactor, measure, measurePaint)) {
            return minimumFontSize;
        }

        double low = minimumFontSize;
        double high = fontSize;
        for (int i = 0; i < 10; i++) {
            double candidate = (low + high) / 2D;
            if (StackedFits(elements, candidate, maxWidth, maxHeight, lineHeightFactor, measure, measurePaint)) {
                low = candidate;
            } else {
                high = candidate;
            }
        }

        return low;
    }

    private static bool StackedFits(
        IReadOnlyList<string> elements,
        double fontSize,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        Func<string?, double, double> measure, Func<string?, double, OfficeTextPaintBounds>? measurePaint) {
        double lineHeight = RoundLineHeight(fontSize * lineHeightFactor);
        var layout = new OfficeTextBlockLayout(CreateStackedLines(elements, fontSize, measure), fontSize,
            lineHeight, 0D, elements.Count * lineHeight);
        double height = OfficeDrawingTextLayout.RequiredFrameHeight(layout, measurePaint);
        if (height > maxHeight + 1e-9D) {
            return false;
        }

        for (int i = 0; i < elements.Count; i++) {
            if (layout.Lines[i].Width > maxWidth) {
                return false;
            }
        }

        return true;
    }

    private static List<OfficeTextLine> CreateStackedLines(IReadOnlyList<string> elements, double fontSize, Func<string?, double, double> measure) {
        var lines = new List<OfficeTextLine>(elements.Count);
        for (int i = 0; i < elements.Count; i++) {
            string element = elements[i];
            lines.Add(new OfficeTextLine(element, Measure(element, fontSize, measure)));
        }

        return lines;
    }

    private static IReadOnlyList<OfficeRichTextRun> FitStackedRichTextRuns(
        IReadOnlyList<OfficeRichTextRun> elements,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        double minimumFontSize,
        Func<string?, double, string?, double> measure, double scale) {
        double fontSize = ResolveMaxRichTextFontSize(elements);
        double minFontSize = Math.Min(fontSize, Math.Max(1D, NormalizePositive(minimumFontSize, 1D)));
        if (StackedRichTextFits(elements, maxWidth, maxHeight, lineHeightFactor, measure, scale)) {
            return elements;
        }

        double minScale = minFontSize / Math.Max(fontSize, 1D);
        IReadOnlyList<OfficeRichTextRun> minimumRuns = ScaleRichTextRuns(elements, minScale);
        if (!StackedRichTextFits(minimumRuns, maxWidth, maxHeight, lineHeightFactor, measure, scale)) {
            return minimumRuns;
        }

        double low = minScale;
        double high = 1D;
        for (int i = 0; i < 10; i++) {
            double candidate = (low + high) / 2D;
            IReadOnlyList<OfficeRichTextRun> scaled = ScaleRichTextRuns(elements, candidate);
            if (StackedRichTextFits(scaled, maxWidth, maxHeight, lineHeightFactor, measure, scale)) {
                low = candidate;
            } else {
                high = candidate;
            }
        }

        return ScaleRichTextRuns(elements, low);
    }

    private static bool StackedRichTextFits(
        IReadOnlyList<OfficeRichTextRun> elements,
        double maxWidth,
        double maxHeight,
        double lineHeightFactor,
        Func<string?, double, string?, double> measure, double scale) {
        double fontSize = ResolveMaxRichTextEffectiveFontSize(elements);
        double lineHeight = RoundLineHeight(fontSize * lineHeightFactor, scale);
        var layout = new OfficeRichTextBlockLayout(CreateStackedRichTextLines(elements, measure, lineHeight),
            lineHeight, 0D, elements.Count * lineHeight);
        if (OfficeDrawingTextLayout.RequiredFrameHeight(layout) > maxHeight + 1e-9D) {
            return false;
        }

        for (int i = 0; i < elements.Count; i++) {
            if (layout.Lines[i].Width > maxWidth) {
                return false;
            }
        }

        return true;
    }

    private static double ResolveMaxRichTextEffectiveFontSize(IReadOnlyList<OfficeRichTextRun> elements) {
        double fontSize = 1D;
        for (int i = 0; i < elements.Count; i++) {
            fontSize = Math.Max(fontSize, elements[i].EffectiveFontSizePoints);
        }

        return fontSize;
    }

    private static List<OfficeRichTextLine> CreateStackedRichTextLines(IReadOnlyList<OfficeRichTextRun> elements, Func<string?, double, string?, double> measure, double lineHeight) {
        var lines = new List<OfficeRichTextLine>(elements.Count);
        for (int i = 0; i < elements.Count; i++) {
            OfficeRichTextRun run = elements[i];
            lines.Add(new OfficeRichTextLine(new[] {
                new OfficeRichTextSegment(
                    run.Text,
                    Measure(run.Text, run.EffectiveFontSizePoints, run.FontFamily, measure),
                    run.FontSizePoints,
                    run.Color,
                    run.Bold,
                    run.Italic,
                    run.Underline,
                    run.FontFamily,
                    run.Strikethrough,
                    run.BackgroundColor,
                    run.UnderlineStyle,
                    run.StrikethroughStyle,
                    run.Baseline) { AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId }
            }, lineHeight));
        }

        return lines;
    }

    private static OfficeRichTextBlockLayout ClipStackedRichTextBlockToHeight(
        List<OfficeRichTextLine> lines,
        double lineHeight,
        double maxWidth,
        double maxHeight,
        Func<string?, double, string?, double> measure,
        bool alreadyClipped) {
        bool clipped = alreadyClipped;
        int maxLines = Math.Max(1, (int)Math.Floor(NormalizeNonNegative(maxHeight) / Math.Max(1D, lineHeight)));
        if (lines.Count > maxLines) {
            clipped = true;
            lines.RemoveRange(maxLines, lines.Count - maxLines);
        }

        for (int i = 0; i < lines.Count; i++) {
            if (lines[i].Width <= maxWidth + 0.01D) {
                continue;
            }

            clipped = true;
            lines[i] = TrimRichTextLineToWidthWithEllipsis(lines[i], maxWidth, new OfficeRichTextMeasurement((value, size, family, _) => measure(value, size, family)));
        }

        double blockWidth = MeasureMaxRichTextLineWidth(lines);
        double blockHeight = MeasureRichTextBlockHeight(lines, lineHeight);
        return new OfficeRichTextBlockLayout(lines, lineHeight, blockWidth, blockHeight, clipped);
    }

    private static IReadOnlyList<string> SplitTextElements(string text, out bool truncated) {
        var elements = new List<string>();
        truncated = false;
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            if (elements.Count >= MaximumLayoutLines) {
                truncated = true;
                break;
            }

            elements.Add(element);
        }

        if (elements.Count == 0) elements.Add(string.Empty);
        return elements;
    }

    private static IReadOnlyList<OfficeRichTextRun> SplitRichTextElements(IReadOnlyList<OfficeRichTextRun> runs, out bool truncated) {
        var elements = new List<OfficeRichTextRun>();
        truncated = false;
        for (int i = 0; i < runs.Count; i++) {
            OfficeRichTextRun run = runs[i];
            string value = NormalizeStackedText(run.Text);
            if (value.Length == 0) {
                continue;
            }

            foreach (string textElement in OfficeTextElements.Enumerate(value)) {
                if (elements.Count >= MaximumLayoutLines) {
                    truncated = true;
                    return elements;
                }

                elements.Add(new OfficeRichTextRun(
                    run.FontSizePoints,
                    textElement,
                    run.Color,
                    run.Bold,
                    run.Italic,
                    run.Underline,
                    run.FontFamily,
                    run.Strikethrough,
                    run.BackgroundColor,
                    run.UnderlineStyle,
                    run.StrikethroughStyle,
                    run.Baseline,
                    null) { AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId });
            }
        }

        return elements;
    }

    private static string NormalizeStackedText(string? text) =>
        NormalizeStackedText(text, out _);

    private static string NormalizeStackedText(string? text, out bool truncated) {
        string bounded = LimitLayoutText(text ?? string.Empty, out bool inputTruncated);
        string expanded = ExpandTabs(bounded);
        string value = LimitLayoutText(expanded, out bool expandedTruncated);
        truncated = inputTruncated || expandedTruncated;
        return value
            .Replace("\r\n", string.Empty)
            .Replace("\r", string.Empty)
            .Replace("\n", string.Empty);
    }
}
