using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // Adding and then subtracting cell padding can differ from the measured
    // glyph sum by a few floating-point bits. Preserve an exact-width fit.
    private const double RichTextWidthTolerance = 0.0000001D;
    private static void MarkRichLineTextSeparator(System.Collections.Generic.IList<RichSeg> line, RichSeg? separatorStyle = null) {
        if (line.Count == 0) {
            return;
        }

        int lastIndex = line.Count - 1;
        line[lastIndex] = line[lastIndex].WithEndsWithTextSeparator(separatorStyle);
    }

    private static void MarkRichLineHardBreak(System.Collections.Generic.IList<RichSeg> line) {
        if (line.Count == 0) {
            return;
        }

        int lastIndex = line.Count - 1;
        line[lastIndex] = line[lastIndex].WithEndsWithHardBreak();
    }

    private static double MeasureRichText(string text, PdfStandardFont font, double fontSize, PdfCreateOptions? options = null) =>
        EstimateSimpleTextWidthForOptions(text, font, fontSize, options);

    private static double MeasureRichText(string text, PdfStandardFont font, PdfNamedFontFace? namedFont, double fontSize, PdfCreateOptions? options = null) =>
        EstimateSimpleTextWidthForOptions(text, font, namedFont, fontSize, options);

    internal static double EffectiveRichFontSize(double fontSize, OfficeTextBaseline baseline) {
        if (baseline == OfficeTextBaseline.Normal) {
            return fontSize;
        }

        if (baseline == OfficeTextBaseline.Superscript) {
            double twoThirds = fontSize * 2D / 3D;
            double rounded = WholeHalfPoints(twoThirds);
            // Below Word's 1pt minimum the half-point step would leave no size at all.
            if (rounded > 0) {
                return rounded;
            }

            return twoThirds;
        }

        return fontSize * 0.65;
    }

    private static double TextRiseForBaseline(double fontSize, OfficeTextBaseline baseline) => baseline switch {
        OfficeTextBaseline.Superscript => WholeHalfPoints(fontSize / 3D),
        OfficeTextBaseline.Subscript => -fontSize * 0.18,
        _ => 0
    };

    // Word sets superscript text in whole half points: two thirds of the run's size, raised by a
    // third of it, each rounded down (a 10pt run is set at 6.5pt and raised 3pt).
    private static double WholeHalfPoints(double points) => Math.Floor(points * 2D + 1e-9) / 2D;

    private static double MeasureRichText(string text, PdfStandardFont font, double fontSize, OfficeTextBaseline baseline, PdfCreateOptions? options = null) =>
        EstimateSimpleTextWidthForOptions(text, font, EffectiveRichFontSize(fontSize, baseline), options);

    private static double MeasureRichText(string text, PdfStandardFont font, PdfNamedFontFace? namedFont, double fontSize, OfficeTextBaseline baseline, PdfCreateOptions? options = null, OfficeTextFeatureSettings? featureSettings = null, double horizontalTextScaling = 100D, double characterSpacing = 0D, OfficeTextDirection textDirection = OfficeTextDirection.Auto, double fontMetricScale = 1D, bool preservesPaintedGlyphs = false) {
        text = WithoutOptionalBreaks(text);
        double effectiveFontSize = EffectiveRichFontSize(fontSize, baseline);
        if (!preservesPaintedGlyphs && horizontalTextScaling == 100D && characterSpacing == 0D && fontMetricScale == 1D) {
            return EstimateSimpleTextWidthForOptions(text, font, namedFont, effectiveFontSize, options, featureSettings);
        }
        if (ContainsLineBreak(text)) {
            double maximum = 0D;
            foreach (string line in text.Split(LayoutLineSeparators, StringSplitOptions.None)) {
                maximum = Math.Max(maximum, MeasureRichText(line, font, namedFont, fontSize, baseline, options,
                    featureSettings, horizontalTextScaling, characterSpacing, textDirection, fontMetricScale, preservesPaintedGlyphs));
            }
            return maximum;
        }

        PdfTextShowCommand command = EncodeTextShowCommand(text, font, namedFont, options, featureSettings, textDirection, fontMetricScale, horizontalTextScaling,
            preservesPaintedGlyphs);
        return MeasureEncodedRichTextWidth(command, effectiveFontSize, horizontalTextScaling, characterSpacing);
    }

    internal static double MeasureEncodedRichTextWidth(PdfTextShowCommand command, double effectiveFontSize,
        double horizontalTextScaling, double characterSpacing) {
        double scaledWidth = command.FontUnitLayoutAdvanceWidth1000.HasValue
            ? command.FontUnitLayoutAdvanceWidth1000.Value * effectiveFontSize / 1000D
            : command.AdvanceWidth1000.GetValueOrDefault() * effectiveFontSize / 1000D * horizontalTextScaling / 100D;
        scaledWidth += GetIntrinsicGlyphTrackingAdvance(command, effectiveFontSize)
            * (command.TrackingBoundaries?.Count(boundary => boundary) ?? 0) * horizontalTextScaling / 100D;
        double advance = scaledWidth + command.GlyphCount * characterSpacing + command.TotalJustificationAdvance;
        if (double.IsNaN(advance) || double.IsInfinity(advance)) {
            throw new InvalidOperationException("The requested glyph width and character spacing produce an invalid text advance.");
        }
        return advance;
    }

    // One signed boundary adjustment in page points, evaluated at the painted size.
    private static double GetIntrinsicGlyphTrackingAdvance(PdfTextShowCommand command, double fontSize) {
        double advance = (command.Tracking?.GetAdjustment(fontSize / command.FontMetricScale) ?? 0D)
            * fontSize / command.UnitsPerEm;
        return command.NegativeTracking ? -advance : advance;
    }

    private static double MeasureRichLineWidth(System.Collections.Generic.IReadOnlyList<RichSeg> line, PdfCreateOptions? options = null) {
        double width = 0D;
        for (int index = 0; index < line.Count; index++) {
            RichSeg segment = line[index];
            if (segment.LeadingSpace) {
                width += segment.LeadingAdvance;
            }

            width += GetRichSegmentWidth(segment);
        }

        return width;
    }

    // An imported paragraph counts its default stops from the text margin: tabCursor is the line's end on that scale. A stop that
    // is only a few twips away counts as reached.
    private static double CalculateDefaultTabAdvance(double lineWidth, double spaceWidth, double tabStopWidth = DefaultParagraphTabStopWidth, double? tabCursor = null) {
        if (lineWidth < 0 || double.IsNaN(lineWidth) || double.IsInfinity(lineWidth) ||
            tabStopWidth <= 0 || double.IsNaN(tabStopWidth) || double.IsInfinity(tabStopWidth)) {
            return spaceWidth;
        }

        // Measured text can end a rounding step before a stop; the start of a line stands exactly where its indent puts it.
        if (tabCursor.HasValue)
            return (Math.Floor((tabCursor.Value + (lineWidth > 0D ? 0.2D : 0.001D)) / tabStopWidth) + 1D) * tabStopWidth - tabCursor.Value;
        double nextStop = (Math.Floor(lineWidth / tabStopWidth) + 1D) * tabStopWidth;
        return Math.Max(spaceWidth, nextStop - lineWidth);
    }

    private static double CalculateTabAdvance(double lineWidth, double followingTextWidth, double spaceWidth, PdfTabAlignment alignment, double tabStopWidth = DefaultParagraphTabStopWidth, string followingText = "", PdfStandardFont followingFont = PdfStandardFont.Helvetica, double fontSize = 12D, OfficeTextBaseline baseline = OfficeTextBaseline.Normal, PdfCreateOptions? options = null, double? maxWidth = null, PdfTabStop? explicitTabStop = null, double lineOriginOffset = 0D, PdfNamedFontFace? followingNamedFont = null, OfficeTextFeatureSettings? featureSettings = null, double horizontalTextScaling = 100D, double characterSpacing = 0D, double? decimalAnchorWidthOverride = null, double? defaultTabCursor = null) {
        if (explicitTabStop == null && alignment == PdfTabAlignment.Left) {
            return CalculateDefaultTabAdvance(lineWidth, spaceWidth, tabStopWidth, defaultTabCursor);
        }

        if (lineWidth < 0 || double.IsNaN(lineWidth) || double.IsInfinity(lineWidth) ||
            followingTextWidth < 0 || double.IsNaN(followingTextWidth) || double.IsInfinity(followingTextWidth) ||
            double.IsNaN(lineOriginOffset) || double.IsInfinity(lineOriginOffset)) {
            return spaceWidth;
        }

        if (explicitTabStop == null &&
            (tabStopWidth <= 0 || double.IsNaN(tabStopWidth) || double.IsInfinity(tabStopWidth))) {
            return spaceWidth;
        }

        double? boundedMaxWidth = maxWidth.HasValue &&
            maxWidth.Value > 0 &&
            !double.IsNaN(maxWidth.Value) &&
            !double.IsInfinity(maxWidth.Value)
                ? maxWidth.Value
                : null;
        if (explicitTabStop != null) {
            alignment = explicitTabStop.Alignment;
        }

        double anchorWidth = alignment switch {
            PdfTabAlignment.Center => followingTextWidth / 2D,
            PdfTabAlignment.Right => followingTextWidth,
            PdfTabAlignment.DecimalSeparator => decimalAnchorWidthOverride ?? MeasureDecimalAnchorWidth(followingText, followingFont, fontSize, baseline, options, followingNamedFont, featureSettings, horizontalTextScaling, characterSpacing, explicitTabStop?.DecimalSeparator),
            _ => 0D
        };
        double nextStop = explicitTabStop?.Position.ToPoints() - lineOriginOffset ?? (Math.Floor(lineWidth / tabStopWidth) + 1D) * tabStopWidth;
        if (boundedMaxWidth.HasValue) {
            nextStop = Math.Min(nextStop, boundedMaxWidth.Value);
        }

        double advance = nextStop - anchorWidth - lineWidth;
        if (explicitTabStop != null) {
            // Word moves text that would run past the line's end from its center or decimal stop back onto the line.
            if (options is { UseFontUnitTextLayout: true } && boundedMaxWidth.HasValue && alignment is PdfTabAlignment.Center or PdfTabAlignment.DecimalSeparator)
                advance = Math.Min(advance, boundedMaxWidth.Value - followingTextWidth - lineWidth);
            return Math.Max(0D, advance);
        }

        if (advance < spaceWidth) {
            if (boundedMaxWidth.HasValue && nextStop >= boundedMaxWidth.Value) {
                return Math.Max(0D, advance);
            }

            double stopsToAdd = Math.Ceiling((spaceWidth - advance) / tabStopWidth);
            nextStop += Math.Max(1D, stopsToAdd) * tabStopWidth;
            if (boundedMaxWidth.HasValue) {
                nextStop = Math.Min(nextStop, boundedMaxWidth.Value);
            }

            advance = nextStop - anchorWidth - lineWidth;
            if (boundedMaxWidth.HasValue && nextStop >= boundedMaxWidth.Value) {
                return Math.Max(0D, advance);
            }
        }

        return Math.Max(spaceWidth, advance);
    }
}
