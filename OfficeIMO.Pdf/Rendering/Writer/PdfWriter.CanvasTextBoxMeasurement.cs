using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private const double RightAlignedInkClearance = .02D;

    /// <summary>Canvas composition and conservative paint bounds in coordinates relative to the box's top left.</summary>
    internal sealed record CanvasTextBoxMeasurement(double ContentHeight, bool TextFits, double TextInkTop,
        double PaintLeft, double PaintTop, double PaintWidth, double PaintHeight);

    internal sealed record UnwrappedCanvasLine(double Advance, double Height, double BaselineOffset);

    /// <summary>Measures the canvas compositor's single line before applying the box width.</summary>
    internal static UnwrappedCanvasLine? MeasureUnwrappedCanvasLine(PdfTextRun run, PdfCanvasTextBoxStyle style,
        PdfCreateOptions options, CancellationToken cancellationToken) {
        var prepared = PrepareCanvasTextBoxText(new[] { run }, double.MaxValue / 4D, style, options,
            cancellationToken: cancellationToken);
        if (prepared.Lines.Count != 1 || prepared.Lines[0] is not RichLine line) return null;
        return new UnwrappedCanvasLine(MeasureRichLineWidth(line, options), prepared.ContentHeight, line.BaselineOffset);
    }

    internal static (bool CanEncode, double? Width) MeasureUnwrappedCanvasWidthWithInk(PdfTextRun run, PdfCanvasTextBoxStyle style,
        PdfCreateOptions options, CancellationToken token) {
        var baseFont = ChooseNormal(style.Font ?? options.DefaultFont);
        if (NormalizeFallbackRuns(new[] { run }, baseFont, options)
            .Any(candidate => !CanWriteRunWithSelectedFont(candidate, baseFont, options))) return (false, null);
        var prepared = PrepareCanvasTextBoxText(new[] { run }, double.MaxValue / 4D, style, options, cancellationToken: token);
        if (prepared.Lines.Count != 1) return (true, null);
        try {
            var (advance, left, right) = MeasureCanvasLineHorizontalInk(prepared.Lines[0], options,
                new Dictionary<byte[], IOfficeBoundedFontProgram>(), token);
            return (true, Math.Max(advance, right) - left);
        } catch (NotSupportedException) {
            return (true, null);
        }
    }

    /// <summary>Uses the renderer's resolved fonts, line placement, insets and shape stroke geometry.</summary>
    internal static CanvasTextBoxMeasurement? MeasureCanvasTextBox(IReadOnlyList<PdfTextRun> runs,
        double width, double height, PdfCanvasTextBoxStyle style, PdfCreateOptions options) {
        double textHeight = height - style.EffectivePaddingTop - style.EffectivePaddingBottom;
        if (!IsFiniteCanvasMeasurement(width) || !IsFiniteCanvasMeasurement(height) ||
            width <= style.EffectivePaddingLeft + style.EffectivePaddingRight + style.TextLeftInset || textHeight <= 0D) return null;
        PdfStandardFont baseFont = ChooseNormal(style.Font ?? options.DefaultFont);
        if (NormalizeFallbackRuns(runs, baseFont, options)
            .Any(run => !CanWriteRunWithSelectedFont(run, baseFont, options))) return null;
        var prepared = PrepareCanvasTextBoxText(runs, width, style, options, textHeight: textHeight);
        if (!IsFiniteCanvasMeasurement(prepared.ContentHeight)) return null;

        double left = double.PositiveInfinity, top = double.PositiveInfinity;
        double right = double.NegativeInfinity, bottom = double.NegativeInfinity;
        bool fits = prepared.ContentHeight + prepared.TextTopInset <= textHeight + .01D;
        double inkTop = double.PositiveInfinity, inkBottom = double.NegativeInfinity;
        double lineBaseline = -GetAscenderForOptions(prepared.BaseFont, prepared.FontSize, options)
            - GetCanvasTextBoxVerticalOffset(style, textHeight, prepared.ContentHeight, prepared.TextTopInset);
        for (int index = 0; index < prepared.Lines.Count; index++) {
            List<RichSeg> line = prepared.Lines[index];
            if (line.Any(segment => !string.IsNullOrWhiteSpace(segment.Text) || segment.InlineElement != null ||
                    segment.Text.Length > 0 && (segment.BackgroundColor.HasValue || segment.Underline || segment.Strike))) {
                double baseline = AdjustRichLineBaseline(lineBaseline, line, options,
                    prepared.FontSize, prepared.BaseFont);
                GetRichLineInkMetrics(line, options, out double ascent, out double descent);
                inkTop = Math.Min(inkTop, -(baseline + ascent));
                inkBottom = Math.Max(inkBottom, -(baseline - descent));
            }
            lineBaseline -= GetRichLineHeight(prepared.LineHeights, index, prepared.Leading);
        }
        bool unmeasuredDecoration = runs.Any(run => run.Underline || run.Strike || run.BackgroundColor.HasValue);
        if (unmeasuredDecoration) Include(style.EffectivePaddingLeft, style.EffectivePaddingTop, prepared.TextWidth, textHeight);
        if (!double.IsPositiveInfinity(inkTop)) {
            if (!IsFiniteCanvasMeasurement(inkTop) || !IsFiniteCanvasMeasurement(inkBottom)) return null;
            // Exact spacing can fit its advances while clipping a larger run's ink.
            fits &= inkTop >= -.01D && inkBottom <= textHeight + .01D;
            double paintTop = unmeasuredDecoration ? 0D : Math.Max(0D, inkTop);
            double paintBottom = unmeasuredDecoration ? textHeight : Math.Min(textHeight, inkBottom);
            Include(style.EffectivePaddingLeft, style.EffectivePaddingTop + paintTop,
                prepared.TextWidth, paintBottom - paintTop);
        }
        OfficeShape? shape = CreateCanvasTextBoxShape(width, height, style);
        if (shape != null && TryGetShapePaintBounds(shape, 0D, 0D, null, "Canvas text box", "shape",
                out double shapeLeft, out double shapeBottom, out double shapeWidth, out double shapeHeight,
                conservativeWhenUnmeasured: true))
            Include(shapeLeft, height - shapeBottom - shapeHeight, shapeWidth, shapeHeight);
        double textInkTop = double.IsPositiveInfinity(inkTop) ? 0D : inkTop;
        if (double.IsPositiveInfinity(left)) return new(prepared.ContentHeight, fits, textInkTop, 0D, 0D, 0D, 0D);
        if (!IsFiniteCanvasMeasurement(left) || !IsFiniteCanvasMeasurement(top) ||
            !IsFiniteCanvasMeasurement(right) || !IsFiniteCanvasMeasurement(bottom)) return null;
        return new(prepared.ContentHeight, fits, textInkTop, left, top, right - left, bottom - top);

        void Include(double x, double y, double w, double h) {
            if (w <= 0D || h <= 0D) return;
            left = Math.Min(left, x); top = Math.Min(top, y);
            right = Math.Max(right, x + w); bottom = Math.Max(bottom, y + h);
        }
    }

    private static bool IsFiniteCanvasMeasurement(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static double[] MeasureRightAlignedCanvasWidths(IReadOnlyList<List<RichSeg>> lines, double width,
        PdfCreateOptions options, CancellationToken token) {
        var widths = new double[lines.Count];
        var fontCache = new Dictionary<byte[], IOfficeBoundedFontProgram>();
        for (int i = 0; i < lines.Count; i++) {
            token.ThrowIfCancellationRequested();
            widths[i] = width;
            double advance, paintLeft, paintRight;
            try {
                (advance, paintLeft, paintRight) = MeasureCanvasLineHorizontalInk(lines[i], options, fontCache, token);
            } catch (NotSupportedException) {
                // The normal paint check still diagnoses lines whose glyphs could not be measured.
                continue;
            }
            double overhang = paintRight - advance;
            if (overhang > 0D && width > advance) {
                double spare = Math.Max(0D, width - (paintRight - paintLeft));
                widths[i] = Math.Max(advance, width - overhang - Math.Min(RightAlignedInkClearance, spare));
            }
        }
        return widths;
    }

    private static (double Advance, double Left, double Right) MeasureCanvasLineHorizontalInk(
        IReadOnlyList<RichSeg> line, PdfCreateOptions options, Dictionary<byte[], IOfficeBoundedFontProgram> fontCache,
        CancellationToken token) {
        double advance = 0D, left = 0D, right = 0D;
        foreach (var segment in line) {
            if (segment.LeadingSpace) advance += segment.LeadingAdvance;
            var paint = GetGlyphPaintBounds(segment, segment.Text, advance, 0D, options, fontCache, cancellationToken: token);
            if (paint is { } bounds) {
                left = Math.Min(left, bounds.Left);
                right = Math.Max(right, bounds.Right);
            }
            advance += GetRichSegmentWidth(segment);
        }
        return (advance, left, right);
    }

    private static double GetCanvasTextBoxVerticalOffset(PdfCanvasTextBoxStyle style, double boxHeight, double contentHeight,
        double topInset) {
        double unusedHeight = Math.Max(0D, boxHeight - contentHeight - topInset);
        return style.VerticalAlign switch {
            PdfVerticalAlign.Middle => topInset + unusedHeight / 2D,
            PdfVerticalAlign.Bottom => topInset + unusedHeight,
            _ => topInset
        };
    }

    // Keep RichLine instances: they carry each composed line's resolved baseline.
    private static (double FontSize, double Leading, PdfStandardFont BaseFont, double TextWidth,
        List<List<RichSeg>> Lines, List<double> LineHeights, double ContentHeight, double TextTopInset)
        PrepareCanvasTextBoxText(IReadOnlyList<PdfTextRun> runs, double width,
            PdfCanvasTextBoxStyle style, PdfCreateOptions options, double? textHeight = null,
            CancellationToken cancellationToken = default) {
        double textWidth = width - style.EffectivePaddingLeft - style.EffectivePaddingRight;
        double size = (style.FontSize?.ToPoints()) ?? options.DefaultFontSize.ToPoints();
        double leading = (style.LineHeight?.ToPoints()) ?? size * 1.2D;
        PdfStandardFont baseFont = ChooseNormal(style.Font ?? options.DefaultFont);
        var wrap = WrapRichRunsWithSpacing(runs, textWidth - style.TextLeftInset, size, baseFont, leading,
            null, DefaultParagraphTabStopWidth, options, style.LineSpacing, cancellationToken: cancellationToken);
        double contentHeight = MeasureRichLinesHeight(wrap.LineHeights, wrap.Lines.Count, leading);
        double topInset = style.TextTopInset;
        if (style.TruncateWrappedLines && !options.EmbedDefaultFonts && wrap.Lines.Count > 0) {
            double overhang = MeasureFirstCanvasLineTopOverhang(wrap.Lines[0], baseFont, size, options);
            if (overhang > .01D) topInset += overhang + .02D;
        }
        if (style.TruncateWrappedLines && textHeight is double height && contentHeight + topInset > height + .01D) {
            double availableHeight = height - topInset;
            contentHeight = 0D;
            int visibleLines = 0;
            while (visibleLines < wrap.Lines.Count) {
                double lineHeight = GetRichLineHeight(wrap.LineHeights, visibleLines, leading);
                if (contentHeight + lineHeight > availableHeight + .01D) break;
                contentHeight += lineHeight;
                visibleLines++;
            }
            // Drop whole composed lines before emitting PDF text or checking the remaining paint.
            wrap.Lines.RemoveRange(visibleLines, wrap.Lines.Count - visibleLines);
            if (wrap.LineHeights.Count > visibleLines)
                wrap.LineHeights.RemoveRange(visibleLines, wrap.LineHeights.Count - visibleLines);
        }
        return (size, leading, baseFont, textWidth, wrap.Lines, wrap.LineHeights, contentHeight, topInset);
    }

    private static double MeasureFirstCanvasLineTopOverhang(List<RichSeg> line, PdfStandardFont baseFont, double size,
        PdfCreateOptions options) {
        double baseline = AdjustRichLineBaseline(-GetAscenderForOptions(baseFont, size, options), line, options, size, baseFont);
        double overhang = 0D;
        foreach (var segment in line) {
            if (segment.NamedFont is not null || segment.InlineElement is not null || segment.Text.Length == 0) continue;
            var paint = GetStandardFontPaintBounds(WithoutOptionalBreaks(segment.Text), segment.Font,
                EffectiveRichFontSize(segment.FontSize, segment.Baseline));
            double rise = TextRiseForBaseline(segment.FontSize, segment.Baseline) + segment.LineAlignmentRise;
            overhang = Math.Max(overhang, baseline + rise - paint.Top);
        }
        return overhang;
    }

    private static OfficeShape? CreateCanvasTextBoxShape(double width, double height, PdfCanvasTextBoxStyle style) {
        if (!style.Background.HasValue && !(style.BorderColor.HasValue && style.BorderWidth.ToPoints() > 0D)) return null;
        OfficeShape shape = style.CornerRadius.ToPoints() > 0D
            ? OfficeShape.RoundedRectangle(width, height, style.CornerRadius.ToPoints()) : OfficeShape.Rectangle(width, height);
        shape.FillColor = style.Background;
        shape.FillOpacity = style.Background.HasValue ? style.BackgroundOpacity : null;
        shape.StrokeColor = style.BorderWidth.ToPoints() > 0D ? style.BorderColor : null;
        shape.StrokeWidth = style.BorderWidth.ToPoints();
        shape.StrokeDashStyle = style.BorderDashStyle;
        shape.StrokeLineCap = style.BorderLineCap;
        shape.StrokeLineJoin = style.BorderLineJoin;
        return shape;
    }
}
