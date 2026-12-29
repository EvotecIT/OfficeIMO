namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static double ResolveRichRunLineAlignmentRise(RichSeg segment, PdfCreateOptions? options, PdfLineSpacing? spacing) {
        if (spacing == null || spacing.FontAlignment == PdfFontLineAlignment.Baseline ||
            segment.InlineElement != null && !UsesInlineRunTextMetrics(segment.InlineElement)) return segment.BaselineShift;
        return segment.BaselineShift + ResolveFontLineAlignmentRise(segment.Font, segment.NamedFont,
            EffectiveRichFontSize(segment.FontSize, segment.Baseline), options, spacing);
    }

    private static double ResolveFontLineAlignmentRise(PdfStandardFont font, PdfNamedFontFace? namedFont,
        double size, PdfCreateOptions? options, PdfLineSpacing? spacing) {
        if (spacing == null || spacing.FontAlignment == PdfFontLineAlignment.Baseline) return 0D;
        double unit = spacing.FontAlignmentPointsPerPixel;
        (double ascent, double descent) = MeasureDeviceLine(font, namedFont, size, options, unit);
        double offset = spacing.FontAlignment switch {
            PdfFontLineAlignment.Top => Math.Max(0D, ascent - 1D),
            PdfFontLineAlignment.Center => ascent - Math.Floor((ascent + descent) / 2D),
            PdfFontLineAlignment.Bottom => -Math.Floor(descent / 2D),
            _ => 0D
        };
        return -offset * unit;
    }

    /// <summary>The font's ascent and descent at a size, in whole steps of the grid the text is painted on.</summary>
    private static (double Ascent, double Descent) MeasureDeviceLine(PdfStandardFont font, PdfNamedFontFace? namedFont,
        double size, PdfCreateOptions? options, double unit) {
        if (ResolveFontLineMetrics(font, namedFont, options) is { } metrics) {
            metrics.GetDeviceMetrics(size, unit, out double ascent, out double descent);
            return (ascent, descent);
        }
        return (Math.Round(GetAscenderForOptions(font, namedFont, size, options) / unit, MidpointRounding.AwayFromZero),
            Math.Round(GetDescenderForOptions(font, namedFont, size, options) / unit, MidpointRounding.AwayFromZero));
    }
}
