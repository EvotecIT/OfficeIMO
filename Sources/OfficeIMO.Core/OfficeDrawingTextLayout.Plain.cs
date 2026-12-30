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
    /// The lines of text without a frame to wrap or align in. As in SVG output, the first baseline is one font size below the top
    /// and only the line breaks of the text itself start a line.
    /// </summary>
    internal static OfficeTextBlockLayout CreateUnwrapped(OfficeDrawingText text, OfficeRasterCanvas textMetrics, double outputScale) {
        double sourceFontSize = text.Font.Size > 0 ? text.Font.Size : 10D;
        double fontSize = sourceFontSize * text.BaselineScale;
        double lineHeight = text.LineHeight ?? sourceFontSize * 1.2D;
        string[] values = OfficeTextLayoutEngine.ExpandTabs(text.RasterText).Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        Func<string?, double, double> measure = (value, size) =>
            textMetrics.MeasureText(value, size * outputScale, text.Font.FamilyName, text.Font.Style) / outputScale;
        // A single line obeys the overflow rule of the text; lines with breaks of their own stay whole.
        if (values.Length == 1 && text.OverflowBehavior == OfficeTextOverflowBehavior.Ellipsis && measure(values[0], fontSize) > text.Width)
            values[0] = OfficeTextLayoutEngine.FindFittingTextElementSlice(values[0], fontSize, text.Width, measure, trimStart: false, ellipsis: "...");
        var lines = new OfficeTextLine[values.Length];
        double width = 0D;
        for (int i = 0; i < lines.Length; i++) {
            lines[i] = new OfficeTextLine(values[i], measure(values[i], fontSize));
            width = Math.Max(width, lines[i].Width);
        }
        return new OfficeTextBlockLayout(lines, fontSize, lineHeight, width, lines.Length * lineHeight) {
            ContentOffsetY = sourceFontSize - fontSize * .84D
        };
    }
}
