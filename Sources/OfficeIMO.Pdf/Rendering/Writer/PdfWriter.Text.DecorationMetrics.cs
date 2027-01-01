using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    internal sealed record TextDecorationMeasurement(double Position, double Thickness);

    /// <summary>Measures an explicit strike band with the same selected font face and baseline as text painting.</summary>
    internal static TextDecorationMeasurement? MeasureStrikethrough(PdfTextRun run, PdfCreateOptions options,
        double pointsPerPixel) => MeasureFontDecoration(run, options, pointsPerPixel, underline: false);

    /// <summary>Measures an explicit underline band with the same selected font face and baseline as text painting.</summary>
    internal static TextDecorationMeasurement? MeasureUnderline(PdfTextRun run, PdfCreateOptions options,
        double pointsPerPixel) => MeasureFontDecoration(run, options, pointsPerPixel, underline: true);

    /// <summary>
    /// The bands of an underline in one of Word's styles, each from its upper edge, or null where the font has no metrics or the
    /// style has no bands. A thick line grows upwards from the lower edge of a single one.
    /// </summary>
    internal static IReadOnlyList<(TextDecorationMeasurement Band, OfficeTextDecorationStyle Style)>? MeasureUnderlineBands(PdfTextRun run,
        PdfCreateOptions options, double pointsPerPixel, bool thick) {
        if (MeasureUnderline(run, options, pointsPerPixel) is not { } single) return null;
        if (thick) {
            double height = Math.Max(single.Thickness, 2D * single.Thickness - pointsPerPixel);
            return new[] { (new TextDecorationMeasurement(single.Position - single.Thickness + height, height), OfficeTextDecorationStyle.Single) };
        }
        switch (run.UnderlineStyle) {
            case OfficeTextDecorationStyle.Single:
            case OfficeTextDecorationStyle.Dotted:
            case OfficeTextDecorationStyle.Dashed:
                return new[] { (single, run.UnderlineStyle) };
            case OfficeTextDecorationStyle.Wavy:
                // The wave is four strokes high and starts one line above a single underline.
                double extent = 4D * InlineRuleWaveStroke;
                return new[] { (new TextDecorationMeasurement(single.Position + single.Thickness, extent), OfficeTextDecorationStyle.Wavy) };
            case OfficeTextDecorationStyle.Double:
                double size = run.FontSize?.ToPoints() ?? options.DefaultFontSize.ToPoints();
                double rise = TextRiseForBaseline(size, run.Baseline) + run.BaselineShift;
                PdfNamedFontFace? named = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace face) ? face : null;
                double descent = MeasureDeviceLine(ResolveFontForRun(run, ChooseNormal(options.DefaultFont)), named,
                    EffectiveRichFontSize(size, run.Baseline), options, pointsPerPixel).Descent;
                (double upper, double lower, double line) = MeasureDoubleUnderline(single.Position - rise - single.Thickness / 2D, single.Thickness, pointsPerPixel, descent);
                return new[] {
                    (new TextDecorationMeasurement(upper + line / 2D + rise, line), OfficeTextDecorationStyle.Single),
                    (new TextDecorationMeasurement(lower + line / 2D + rise, line), OfficeTextDecorationStyle.Single)
                };
            default:
                return null;
        }
    }

    private static TextDecorationMeasurement? MeasureFontDecoration(PdfTextRun run, PdfCreateOptions options,
        double pointsPerPixel, bool underline) {
        PdfStandardFont font = ResolveFontForRun(run, ChooseNormal(options.DefaultFont));
        PdfNamedFontFace? namedFont = options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic,
            out PdfNamedFontFace resolved) ? resolved : null;
        OfficeOpenTypeDecorationMetrics? metrics = ResolveFontDecorationMetrics(font, namedFont, options);
        OfficeOpenTypeDecorationMetrics.Metric? selected = underline ? metrics?.Underline : metrics?.Strikethrough;
        if (selected is not { } metric) return null;
        double size = (run.FontSize?.ToPoints()) ?? options.DefaultFontSize.ToPoints();
        metric.GetDeviceMetrics(EffectiveRichFontSize(size, run.Baseline), pointsPerPixel,
            out double position, out double thickness);
        return new TextDecorationMeasurement(position + TextRiseForBaseline(size, run.Baseline) + run.BaselineShift, thickness);
    }

    private static OfficeOpenTypeDecorationMetrics? ResolveFontDecorationMetrics(
        PdfStandardFont font, PdfNamedFontFace? namedFont, PdfCreateOptions options) {
        if (namedFont.HasValue) {
            if (options.TryGetNamedFontProgram(namedFont.Value, out PdfTrueTypeFontProgram? namedTrueType) && namedTrueType != null)
                return namedTrueType.DecorationMetrics;
            if (options.TryGetNamedOpenTypeCffFontProgram(namedFont.Value, out PdfOpenTypeCffFontProgram? namedCff) && namedCff != null)
                return namedCff.DecorationMetrics;
        }
        if (options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? trueType) && trueType != null)
            return trueType.DecorationMetrics;
        if (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out PdfOpenTypeCffFontProgram? cff) && cff != null)
            return cff.DecorationMetrics;
        return null;
    }
}
