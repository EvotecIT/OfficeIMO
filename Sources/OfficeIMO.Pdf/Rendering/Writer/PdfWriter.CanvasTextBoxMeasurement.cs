using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private const double RightAlignedInkClearance = .02D;

    /// <summary>Measures the canvas compositor's single line before applying the box width.</summary>
    internal static PdfCanvasTextLineMeasurement? MeasureUnwrappedCanvasLine(PdfTextRun run, PdfCanvasTextBoxStyle style,
        PdfCreateOptions options, bool measurePaint, CancellationToken cancellationToken) {
        // Measure the run a text box would draw: the box's font, size and color fill what the run leaves unset.
        run = PdfPageCanvas.ApplyTextBoxDefaults(new[] { run }, style)[0];
        var baseFont = ChooseNormal(style.Font ?? options.DefaultFont);
        bool canEncode = NormalizeFallbackRuns(new[] { run }, baseFont, options)
            .All(candidate => CanWriteRunWithSelectedFont(candidate, baseFont, options, allowLayoutControls: true));
        var prepared = PrepareCanvasTextBoxText(new[] { run }, double.MaxValue / 4D, style, options,
            cancellationToken: cancellationToken);
        if (prepared.Lines.Count != 1 || prepared.Lines[0] is not RichLine line) return null;
        double? paintWidth = null;
        if (measurePaint && canEncode) {
            try {
                var (advance, left, right) = MeasureCanvasLineHorizontalInk(line, options,
                    new Dictionary<byte[], IOfficeBoundedFontProgram>(), cancellationToken);
                paintWidth = Math.Max(advance, right) - left;
            } catch (NotSupportedException) {
                // Glyph outlines are unavailable; the caller decides whether advance widths are enough.
            }
        }
        return new PdfCanvasTextLineMeasurement(MeasureRichLineWidth(line, options), prepared.ContentHeight,
            line.BaselineOffset, canEncode, paintWidth);
    }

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
        return style.VerticalAlignment switch {
            OfficeTextVerticalAlignment.Center => topInset + unusedHeight / 2D,
            OfficeTextVerticalAlignment.Bottom => topInset + unusedHeight,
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
        // Spacing measured in the font's own line box is the least a line takes.
        double leading = style.LineHeight?.ToPoints() ??
            (style.LineSpacing is { FontLineBoxMultiplier: not null } spacing ? spacing.GetAdvance(size) : size * 1.2D);
        PdfStandardFont baseFont = ChooseNormal(style.Font ?? options.DefaultFont);
        var wrap = WrapRichRunsWithSpacing(runs, textWidth - style.EffectiveTextLeftInset, size, baseFont, leading,
            null, DefaultParagraphTabStopWidth, options, style.LineSpacing, cancellationToken: cancellationToken);
        double contentHeight = MeasureRichLinesHeight(wrap.LineHeights, wrap.Lines.Count, leading);
        double topInset = style.EffectiveTextTopInset;
        if (style.TruncateWrappedLines && !options.EmbedDefaultFonts && wrap.Lines.Count > 0) {
            double overhang = MeasureFirstCanvasLineTopOverhang(wrap.Lines[0], baseFont, size, options);
            if (overhang > .01D) topInset += overhang + .02D;
        }
        if (style.TruncateWrappedLines && textHeight is double height && contentHeight + topInset > height + .01D) {
            double availableHeight = height - topInset;
            double advance = 0D;
            int visibleLines = 0;
            while (visibleLines < wrap.Lines.Count) {
                // Admit a line by the height its own text occupies; its trailing advance only places a following line.
                double lineHeight = GetRichLineHeight(wrap.LineHeights, visibleLines, leading);
                if (advance + MeasureCanvasLineOccupiedHeight(wrap.Lines[visibleLines], lineHeight, options)
                    > availableHeight + .01D) break;
                advance += lineHeight;
                visibleLines++;
            }
            // A final line admitted by its occupied height fills the frame; its unused trailing advance is not overflow.
            contentHeight = Math.Min(advance, availableHeight);
            // Drop whole composed lines before emitting PDF text or checking the remaining paint.
            wrap.Lines.RemoveRange(visibleLines, wrap.Lines.Count - visibleLines);
            if (wrap.LineHeights.Count > visibleLines)
                wrap.LineHeights.RemoveRange(visibleLines, wrap.LineHeights.Count - visibleLines);
        }
        return (size, leading, baseFont, textWidth, wrap.Lines, wrap.LineHeights, contentHeight, topInset);
    }

    // From the line top to the lower of its descent and its painted standard glyphs, never more than the line's advance.
    private static double MeasureCanvasLineOccupiedHeight(List<RichSeg> line, double lineHeight, PdfCreateOptions options) {
        if (line is not RichLine composed) return lineHeight;
        GetRichLineInkMetrics(line, options, out _, out double descent);
        foreach (var segment in line) {
            if (segment.NamedFont is not null || segment.InlineElement is not null || segment.Text.Length == 0) continue;
            var paint = GetStandardFontPaintBounds(WithoutOptionalBreaks(segment.Text), segment.Font,
                EffectiveRichFontSize(segment.FontSize, segment.Baseline));
            double rise = TextRiseForBaseline(segment.FontSize, segment.Baseline) + segment.LineAlignmentRise;
            descent = Math.Max(descent, paint.Bottom - rise);
        }
        double occupied = composed.BaselineOffset + descent;
        return occupied > 0D ? Math.Min(lineHeight, occupied) : lineHeight;
    }

    private static double MeasureFirstCanvasLineTopOverhang(List<RichSeg> line, PdfStandardFont baseFont, double size,
        PdfCreateOptions options) {
        // Measured from the line's own top, so there is no page grid to place it on.
        double baseline = line is RichLine rich ? -rich.BaselineOffset
            : AdjustRichLineBaseline(-GetAscenderForOptions(baseFont, size, options), line, options, size, baseFont);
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
