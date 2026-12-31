namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingTextLayout {
    /// <summary>
    /// Measures an ordinary Drawing text frame for SVG and raster output, in document units. A canvas that paints at
    /// <paramref name="outputScale"/> measures at that size, because it selects optical sizes and tracking for it.
    /// </summary>
    internal static OfficeTextBlockLayout CreateWithRasterMetrics(OfficeDrawingText text, double contentWidth,
        double contentHeight, OfficeRasterCanvas textMetrics, double outputScale = 1D) {
        double sourceFontSize = text.Font.Size > 0 ? text.Font.Size : 10D;
        double fontSize = sourceFontSize * text.BaselineScale;
        double lineHeightFactor = ResolveLineHeightFactor(text.LineHeight, fontSize);
        double minimumFontSize = Math.Min(6D, fontSize);
        Func<string?, double, double> measure = (value, size) =>
            textMetrics.MeasureText(value, size * outputScale, text.Font.FamilyName, text.Font.Style) / outputScale;
        Func<string?, double, OfficeTextPaintBounds> measurePaint = (value, size) =>
            textMetrics.MeasureTextPaintBounds(value, size * outputScale, text.Font.FamilyName, text.Font.Style).Scale(1D / outputScale);
        return text.StackedText
            ? OfficeTextLayoutEngine.LayoutStackedTextBlockCore(
                text.RasterText,
                fontSize,
                contentWidth,
                contentHeight,
                lineHeightFactor,
                minimumFontSize,
                measure,
                text.ShrinkToFit,
                measurePaint)
            : text.ShrinkToFit && text.WrapText
            ? OfficeTextLayoutEngine.FitWrappedTextCore(
                text.RasterText,
                fontSize,
                contentWidth,
                contentHeight,
                lineHeightFactor,
                minimumFontSize,
                measure,
                text.ParagraphIndent,
                measurePaint)
            : OfficeTextLayoutEngine.LayoutTextBlock(
                text.RasterText,
                fontSize,
                contentWidth,
                contentHeight,
                lineHeightFactor,
                minimumFontSize,
                measure,
                wrap: text.WrapText,
                forceSingleLine: false,
                shrinkToFit: text.ShrinkToFit,
                overflowBehavior: text.OverflowBehavior,
                paragraphIndent: text.ParagraphIndent);
    }

    /// <summary>
    /// The part of an unwrapped line that SVG and raster output show: the whole line when it fits the frame, and otherwise its beginning
    /// with an ellipsis. Lines with breaks of their own, positioned text and text that is clipped instead stay whole.
    /// </summary>
    internal static string ShortenToFrame(OfficeDrawingText text, string line, OfficeRasterCanvas textMetrics, double outputScale = 1D) {
        if (text.OverflowBehavior != OfficeTextOverflowBehavior.Ellipsis || text.TextAdvanceWidth.HasValue || text.GlyphTransform.HasValue ||
            text.OutlineStrokeColor.HasValue || text.BaselineScale != 1D || text.BaselineOffset != 0D || !text.FeatureSettings.IsDefault ||
            !string.Equals(text.FontPalette, "normal", StringComparison.OrdinalIgnoreCase) || line.IndexOfAny(LineBreaks) >= 0) return line;
        // A frame of exactly the measured width holds its text at every output scale.
        double size = (text.Font.Size > 0D ? text.Font.Size : 10D) * outputScale;
        return textMetrics.FitTextToWidth(line, size, text.Width * outputScale * (1D + 1E-9D), text.Font.FamilyName, text.Font.Style);
    }

    private static readonly char[] LineBreaks = { '\r', '\n' };

    /// <summary>
    /// The lines of text without a frame to wrap or align in. As in SVG output, the first baseline is one font size below the top
    /// and only the line breaks of the text itself start a line.
    /// </summary>
    internal static OfficeTextBlockLayout CreateUnwrapped(OfficeDrawingText text, OfficeRasterCanvas textMetrics, double outputScale) {
        double sourceFontSize = text.Font.Size > 0 ? text.Font.Size : 10D;
        double fontSize = sourceFontSize * text.BaselineScale;
        double lineHeight = text.LineHeight ?? sourceFontSize * 1.2D;
        Func<string?, double, double> measure = (value, size) =>
            textMetrics.MeasureText(value, size * outputScale, text.Font.FamilyName, text.Font.Style) / outputScale;
        IReadOnlyList<OfficeTextLine> lines = OfficeTextLayoutEngine.MeasureUnwrappedLines(text.RasterText, fontSize, measure);
        if (lines.Count == 1) {
            string shortened = ShortenToFrame(text, lines[0].Text, textMetrics, outputScale);
            if (!string.Equals(shortened, lines[0].Text, StringComparison.Ordinal)) lines = new[] { new OfficeTextLine(shortened, measure(shortened, fontSize)) };
        }
        double width = 0D;
        foreach (OfficeTextLine line in lines) width = Math.Max(width, line.Width);
        return new OfficeTextBlockLayout(lines, fontSize, lineHeight, width, lines.Count * lineHeight) {
            ContentOffsetY = sourceFontSize - fontSize * .84D
        };
    }
}
