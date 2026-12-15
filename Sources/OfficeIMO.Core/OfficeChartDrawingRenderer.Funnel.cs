namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static void AddFunnelSeries(OfficeDrawing drawing, OfficeChartSnapshot snapshot,
        double width, double height, double contentTop) {
        var (style, layout) = (snapshot.Style, snapshot.Layout);
        var categories = snapshot.Data.Categories;
        if (snapshot.Data.Series.Count == 0 || categories.Count == 0) return;
        if (snapshot.Data.Series.Count != 1)
            throw new NotSupportedException("A funnel chart requires a single series of stage values.");

        var series = snapshot.Data.Series[0];
        double total = GetPositiveSeriesNormalizedTotal(series, categories.Count, out double scale);

        double padding = Math.Min(8D, Math.Min(width, height) / 10D);
        double topBand = layout.LegendPosition == OfficeChartLegendPosition.Top
            ? GetCategoryLegendBandHeight(categories, width - 2D * padding, layout) : 0D;
        double bottomBand = layout.LegendPosition == OfficeChartLegendPosition.Bottom
            ? GetCategoryLegendBandHeight(categories, width - 2D * padding, layout) : 0D;
        double legendWidth = GetCategoryLegendWidth(categories, width, layout);
        bool legendLeft = layout.LegendPosition == OfficeChartLegendPosition.Left;
        double plotLeft = (legendLeft ? legendWidth : 0D) + padding;
        double plotTop = contentTop + topBand + padding;
        double plotWidth = width - legendWidth - 2D * padding;
        double plotHeight = height - plotTop - bottomBand - padding;
        if (plotWidth <= 0D || plotHeight <= 0D) return;

        double center = plotLeft + plotWidth / 2D;
        double stageHeight = plotHeight / categories.Count;
        double gap = Math.Min(1D, stageHeight / 8D);
        // Keep equal-height stages proportional by area. The two edge widths have the same
        // midpoint width for each stage, including the widest stage.
        double maxHalfWidth = plotWidth / 2.25D;
        for (int i = 0; i < categories.Count; i++) {
            if (!TryGetSeriesValue(series, i, out double value) || value < 0D) continue;
            double normalized = scale > 0D ? value / scale : 0D;
            double halfWidth = maxHalfWidth * normalized;
            double topHalfWidth = halfWidth * 1.125D;
            double bottomHalfWidth = halfWidth * .875D;
            double top = plotTop + i * stageHeight;
            double bottom = Math.Min(height, plotTop + (i + 1) * stageHeight - gap);
            if (value > 0D) {
                AddStyledPointPolygon(drawing, [
                    new(center - topHalfWidth, top), new(center + topHalfWidth, top),
                    new(center + bottomHalfWidth, bottom), new(center - bottomHalfWidth, bottom)
                ], GetPointColor(style, series, i), GetPointStyle(series, i), null, 0D);
            }

            if (ShouldShowDataLabel(layout, 0, i)) {
                string text = FormatDataLabel(layout, categories[i], series, value, total, total > 0D ? normalized / total : 0D, i);
                double labelWidth = MeasureDataLabelText(text, layout) + 6D;
                double labelHeight = layout.DataLabelFontSize.ToPoints() + 4D;
                double availableLabelWidth = value == 0D ? plotWidth : 2D * bottomHalfWidth;
                if (text.Length != 0 && bottom - top >= labelHeight && labelWidth <= availableLabelWidth) {
                    var textColor = value > 0D ? GetPointDataLabelColor(style, series, i)
                        : style.DataLabelFillColor is OfficeColor fill
                            ? GetReadableDataLabelColor(CompositeLabelFill(fill, style.BackgroundColor)) : style.TextColor;
                    AddDataLabel(drawing, layout, style, text, center - labelWidth / 2D, (top + bottom - labelHeight) / 2D,
                        labelWidth, labelHeight, OfficeTextAlignment.Center, textColor);
                }
            }
        }

        if (!layout.ShowLegend) return;
        var colors = GetCategoryPointColors(style, series, categories.Count);
        if (layout.LegendLayout is OfficeChartManualLayout legendLayout) {
            AddPlacedCategoryLegend(drawing, categories, legendLayout, width, height, contentTop, topBand,
                bottomBand, legendWidth, plotTop, plotHeight, style, layout, colors, series.PointStyles);
        } else if (layout.OverlayLegend) {
            AddOverlayCategoryLegend(drawing, categories, plotLeft, plotTop, plotWidth, plotHeight,
                style, layout, colors, series.PointStyles);
        } else if (topBand > 0D || bottomBand > 0D) {
            AddCategoryLegendBand(drawing, categories, padding, topBand > 0D ? contentTop : height - bottomBand,
                width - 2D * padding, style, layout, colors, series.PointStyles);
        } else if (legendWidth > 2D * padding) {
            AddCategoryLegend(drawing, categories, (legendLeft ? 0D : width - legendWidth) + padding, plotTop,
                legendWidth - 2D * padding, plotHeight, style, layout, colors, series.PointStyles);
        }
    }
}
