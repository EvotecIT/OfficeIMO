namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Intrinsic measurements answer how much fixed content demands. A rule
    // demands no minimum width; finite layout supplies its actual ink width.
    private enum RichWrapPurpose { Layout, IntrinsicMeasurement }

    private static (List<List<RichSeg>> Lines, List<double> LineHeights) WrapRichRunsIntrinsic(
        IEnumerable<PdfTextRun> runs, double maxWidthPts, double fontSize, PdfStandardFont baseFont,
        double lineHeight, double? firstLineWidthPts, double tabStopWidth, PdfCreateOptions? options) =>
        WrapRichRunsCoreWithFirstLineOrigin(runs, maxWidthPts, fontSize, baseFont, lineHeight,
            firstLineWidthPts, null, tabStopWidth, options, purpose: RichWrapPurpose.IntrinsicMeasurement);

    private static bool UsesInlineRunTextMetrics(PdfInlineElement? element) =>
        element is PdfInlineRule or PdfInlineBox { UsesRunTextMetrics: true } or
            PdfInlineFormWidget { SourceRun: not null };

    /// <summary>The thickness of a wavy band's line, two dots of Word's layout.</summary>
    internal const double InlineRuleWaveStroke = 0.24D;
    private const double InlineRuleWaveHalfPeriod = 1.2D;

    /// <summary>Draws the dots, dashes or wave of a band. The dots and dashes are as thick as the band.</summary>
    private static void AppendInlineRulePattern(ContentStreamBuilder content, PdfInlineRule.InkBand band, double x, double baseline, double width) {
        double middle = baseline + band.BaselineOffset + band.Height / 2D, end = x + width;
        content.SaveState().StrokeColor(band.Color);
        if (band.Style == OfficeTextDecorationStyle.Wavy) {
            double amplitude = Math.Max(0D, band.Height - InlineRuleWaveStroke) / 2D;
            // A page is at most 14400 points wide, which bounds the number of half waves.
            content.LineWidth(InlineRuleWaveStroke).LineJoin(1).MoveTo(x, middle + amplitude);
            for (double left = x; left < end; left += InlineRuleWaveHalfPeriod) {
                double right = Math.Min(end, left + InlineRuleWaveHalfPeriod), half = (left + right) / 2D;
                content.CubicTo(half, middle + amplitude, half, middle - amplitude, right, middle - amplitude);
                amplitude = -amplitude;
            }
        } else {
            (double ink, double gap) = band.Style == OfficeTextDecorationStyle.Dashed ? (5.5D, 2.67D) : (2D, 2D);
            content.LineWidth(band.Height).StrokeDash(ink * band.Height, gap * band.Height).MoveTo(x, middle).LineTo(end, middle);
        }
        content.StrokePath().RestoreState();
    }

    private static PdfInlineBox ResolveInlineRule(PdfInlineRule rule, double availableWidth, RichWrapPurpose purpose) {
        double width = purpose == RichWrapPurpose.IntrinsicMeasurement ? 0D : Math.Max(0D, availableWidth);
        if ((rule.MaximumWidth?.ToPoints()) is double maximum) width = Math.Min(width, maximum);
        return PdfInlineBox.FromRule(rule, width);
    }
}
