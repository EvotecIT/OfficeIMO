using System.Globalization;

namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static double GetSeriesLegendWidth(IReadOnlyList<OfficeSeries> series, double chartWidth, OfficeChartLayout layout,
        bool overlaid = false) {
        if (!ShouldRenderLegendSide(layout, overlaid) || IsTooNarrowForLegend(layout, chartWidth, 180D)) {
            return 0D;
        }

        List<int> legendIndexes = GetLegendSeriesIndexes(series);
        if (legendIndexes.Count == 0) {
            return 0D;
        }

        if (MeasureOfficeLegendWidth(series, layout) is double measured)
            return BoundLegendWidth(measured, chartWidth, layout.SeriesLegendWidthRatio);
        double widest = 0D;
        for (int i = 0; i < legendIndexes.Count; i++) {
            int seriesIndex = legendIndexes[i];
            string name = GetLegendSeriesName(series, seriesIndex);
            widest = Math.Max(widest, Math.Min(72D, name.Length * 6D));
        }

        return BoundLegendWidth(Math.Max(58D, widest + 34D), chartWidth, layout.SeriesLegendWidthRatio);
    }

    private static double GetOverlaySeriesLegendWidth(IReadOnlyList<OfficeSeries> series, double chartWidth, OfficeChartLayout layout) {
        List<int> legendIndexes = GetLegendSeriesIndexes(series);
        if (!layout.ShowLegend || legendIndexes.Count == 0 || IsTooNarrowForLegend(layout, chartWidth, 120D)) {
            return 0D;
        }

        if (MeasureOfficeLegendWidth(series, layout) is double measured)
            return BoundLegendWidth(measured, chartWidth, layout.SeriesLegendWidthRatio);
        double widest = 0D;
        for (int i = 0; i < legendIndexes.Count; i++) {
            int seriesIndex = legendIndexes[i];
            string name = GetLegendSeriesName(series, seriesIndex);
            widest = Math.Max(widest, Math.Min(72D, name.Length * 6D));
        }

        return BoundLegendWidth(Math.Max(58D, widest + 34D), chartWidth, layout.SeriesLegendWidthRatio);
    }

    // Office fits the legend to its longest name.
    private static double? MeasureOfficeLegendWidth(IReadOnlyList<OfficeSeries> series, OfficeChartLayout layout) =>
        layout.PlotDetails?.OfficeAxisSteps != true ? null :
            GetLegendSeriesIndexes(series).Max(index => MeasureLegendText(GetLegendSeriesName(series, index), layout)) +
            GetLegendKeyWidth(layout, series) + layout.LegendTextGap.ToPoints() + 12D;

    private static string GetLegendSeriesName(IReadOnlyList<OfficeSeries> series, int index) =>
        string.IsNullOrWhiteSpace(series[index].Name) ? "Series " + (index + 1).ToString(CultureInfo.InvariantCulture) : series[index].Name;

    private static double GetCategoryLegendWidth(IReadOnlyList<string> categories, double chartWidth, OfficeChartLayout layout,
        bool overlaid = false) {
        if (!ShouldRenderLegendSide(layout, overlaid) || IsTooNarrowForLegend(layout, chartWidth, 180D)) {
            return 0D;
        }

        List<int> legendIndexes = GetCategoryLegendIndexes(categories, layout);
        if (legendIndexes.Count == 0) {
            return 0D;
        }

        double widest = 0D;
        for (int i = 0; i < legendIndexes.Count; i++) {
            int categoryIndex = legendIndexes[i];
            string name = GetCategoryLegendName(categories, categoryIndex, layout);
            widest = Math.Max(widest, Math.Min(78D, name.Length * 6D));
        }

        return BoundLegendWidth(Math.Max(62D, widest + 34D), chartWidth, layout.CategoryLegendWidthRatio);
    }

    // Office lists a category without a name with its key alone.
    private static string GetCategoryLegendName(IReadOnlyList<string> categories, int index, OfficeChartLayout layout) =>
        !string.IsNullOrWhiteSpace(categories[index]) ? categories[index] :
        IsOfficeChart(layout) ? string.Empty : "Category " + (index + 1).ToString(CultureInfo.InvariantCulture);

    private static double GetOverlayCategoryLegendWidth(IReadOnlyList<string> categories, double chartWidth, OfficeChartLayout layout) {
        List<int> legendIndexes = GetCategoryLegendIndexes(categories, layout);
        if (!layout.ShowLegend || legendIndexes.Count == 0 || IsTooNarrowForLegend(layout, chartWidth, 120D)) {
            return 0D;
        }

        double widest = 0D;
        for (int i = 0; i < legendIndexes.Count; i++) {
            int categoryIndex = legendIndexes[i];
            string name = GetCategoryLegendName(categories, categoryIndex, layout);
            widest = Math.Max(widest, Math.Min(78D, name.Length * 6D));
        }

        return BoundLegendWidth(Math.Max(62D, widest + 34D), chartWidth, layout.CategoryLegendWidthRatio);
    }

    private static double BoundLegendWidth(double desired, double chartWidth, double ratio) =>
        Math.Min(desired, chartWidth * ratio);

    private static void AddSeriesLegend(OfficeDrawing drawing, IReadOnlyList<OfficeSeries> series, double x, double y, double width, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout, OfficeChartType chartKind = OfficeChartType.ColumnClustered) {
        List<int> legendIndexes = GetLegendSeriesIndexes(series);
        if (!layout.ShowLegend || legendIndexes.Count == 0) {
            return;
        }

        bool office = IsOfficeChart(layout);
        bool lineKeys = HasLineKeys(layout, series);
        double textOffset = GetLegendKeyWidth(layout, series) + layout.LegendTextGap.ToPoints();
        // A legend above or below the plot passes through here with no width.
        if (width <= 0D && !ShouldRenderLegendSide(layout) || !FitsLegendEntry(layout, width, textOffset, 28D)) return;
        OfficeColor legendTextColor = GetLegendTextColor(style);
        double rowHeight = layout.LegendRowHeight.ToPoints();
        double visibleRows = Math.Min(legendIndexes.Count, Math.Max(1D, Math.Floor(plotHeight / rowHeight)));
        ReportHiddenLegendEntries(layout, legendIndexes.Count, visibleRows);
        // A top-right legend (OOXML tr) starts at the top of its column instead of being centred on the plot.
        double startY = layout.LegendPosition == OfficeChartLegendPosition.TopRight ? y :
            y + Math.Max(0D, (plotHeight - visibleRows * rowHeight) / 2D);
        if (IsOfficeChart(layout) && startY + rowHeight > drawing.Height) {
            ReportHiddenLegendEntries(layout, legendIndexes.Count, 0D);
            return;
        }
        AddLegendFrame(drawing, x - 2D, startY - 2D, width + 4D, visibleRows * rowHeight + 4D, style);
        for (int i = 0; i < legendIndexes.Count && i < visibleRows; i++) {
            int seriesIndex = legendIndexes[i];
            double rowY = startY + i * rowHeight;
            double swatchOffset = Math.Max(0D, (rowHeight - layout.LegendSwatchSize.ToPoints()) / 2D);
            if (office) AddSeriesKey(drawing, series[seriesIndex].ChartType ?? chartKind, series[seriesIndex], GetSeriesColor(style, series, seriesIndex),
                x, GetLegendKeyCenter(rowY, rowHeight, layout), layout.LegendFontSize.ToPoints(), lineKeys);
            else AddLegendSwatch(drawing, x, rowY + swatchOffset, layout.LegendSwatchSize.ToPoints(), GetSeriesColor(style, series, seriesIndex), series[seriesIndex].SeriesStyle,
                UsesLineLegendSwatch(series[seriesIndex], chartKind));
            string name = GetLegendSeriesName(series, seriesIndex);
            AddChartText(drawing, name, x + textOffset, rowY, width - textOffset, rowHeight, layout.LegendFontSize.ToPoints(), legendTextColor, OfficeAlignment.Left, style, layout.LegendFontFamily, layout.LegendFontStyle);
        }
    }

    private static void AddCategoryLegend(OfficeDrawing drawing, IReadOnlyList<string> categories, double x, double y, double width, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout, IReadOnlyList<OfficeColor?>? pointColors = null, IReadOnlyList<OfficeChartPointStyle?>? pointStyles = null) {
        if (!layout.ShowLegend || width <= 0D && !ShouldRenderLegendSide(layout) || !FitsLegendEntry(layout, width, layout.LegendSwatchSize.ToPoints() + layout.LegendTextGap.ToPoints(), 28D)) {
            return;
        }

        List<int> legendIndexes = GetCategoryLegendIndexes(categories, layout);
        if (legendIndexes.Count == 0) {
            return;
        }

        OfficeColor legendTextColor = GetLegendTextColor(style);
        double rowHeight = layout.LegendRowHeight.ToPoints();
        double visibleRows = Math.Min(legendIndexes.Count, Math.Max(1D, Math.Floor(plotHeight / rowHeight)));
        ReportHiddenLegendEntries(layout, legendIndexes.Count, visibleRows);
        // A top-right legend (OOXML tr) starts at the top of its column instead of being centred on the plot.
        double startY = layout.LegendPosition == OfficeChartLegendPosition.TopRight ? y :
            y + Math.Max(0D, (plotHeight - visibleRows * rowHeight) / 2D);
        if (IsOfficeChart(layout) && startY + rowHeight > drawing.Height) {
            ReportHiddenLegendEntries(layout, legendIndexes.Count, 0D);
            return;
        }
        AddLegendFrame(drawing, x - 2D, startY - 2D, width + 4D, visibleRows * rowHeight + 4D, style);
        for (int i = 0; i < legendIndexes.Count && i < visibleRows; i++) {
            int categoryIndex = legendIndexes[i];
            double rowY = startY + i * rowHeight;
            double swatchOffset = Math.Max(0D, (rowHeight - layout.LegendSwatchSize.ToPoints()) / 2D);
            AddPointSwatch(drawing, x, rowY + swatchOffset, layout.LegendSwatchSize.ToPoints(), GetPointColor(style, pointColors, categoryIndex), GetPointStyle(pointStyles, categoryIndex));
            string name = GetCategoryLegendName(categories, categoryIndex, layout);
            double textOffset = layout.LegendSwatchSize.ToPoints() + layout.LegendTextGap.ToPoints();
            AddChartText(drawing, name, x + textOffset, rowY, width - textOffset, rowHeight, layout.LegendFontSize.ToPoints(), legendTextColor, OfficeAlignment.Left, style, layout.LegendFontFamily, layout.LegendFontStyle);
        }
    }

    private static void AddOverlaySeriesLegend(OfficeDrawing drawing, IReadOnlyList<OfficeSeries> series, double plotLeft, double plotTop, double plotWidth, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout, OfficeChartType chartKind = OfficeChartType.ColumnClustered) {
        double width = GetOverlaySeriesLegendWidth(series, plotWidth, layout);
        if (width <= 0D) {
            return;
        }

        double x = layout.LegendPosition == OfficeChartLegendPosition.Left
            ? plotLeft + 4D
            : Math.Max(plotLeft + 4D, plotLeft + plotWidth - width - 4D);
        double availableHeight = Math.Max(20D, plotHeight - 8D);
        double y = layout.LegendPosition == OfficeChartLegendPosition.Bottom
            ? plotTop + Math.Max(4D, plotHeight - availableHeight - 4D)
            : plotTop + 4D;
        AddSeriesLegend(drawing, series, x, y, width, availableHeight, style, layout, chartKind);
    }

    private static void AddOverlayCategoryLegend(OfficeDrawing drawing, IReadOnlyList<string> categories, double plotLeft, double plotTop, double plotWidth, double plotHeight, OfficeChartStyle style, OfficeChartLayout layout, IReadOnlyList<OfficeColor?>? pointColors = null, IReadOnlyList<OfficeChartPointStyle?>? pointStyles = null) {
        double width = GetOverlayCategoryLegendWidth(categories, plotWidth, layout);
        if (width <= 0D) {
            return;
        }

        double x = layout.LegendPosition == OfficeChartLegendPosition.Left
            ? plotLeft + 4D
            : Math.Max(plotLeft + 4D, plotLeft + plotWidth - width - 4D);
        double availableHeight = Math.Max(20D, plotHeight - 8D);
        double y = layout.LegendPosition == OfficeChartLegendPosition.Bottom
            ? plotTop + Math.Max(4D, plotHeight - availableHeight - 4D)
            : plotTop + 4D;
        AddCategoryLegend(drawing, categories, x, y, width, availableHeight, style, layout, pointColors, pointStyles);
    }

    private static double GetSeriesLegendBandHeight(IReadOnlyList<OfficeSeries> series, double chartWidth, OfficeChartLayout layout) {
        if (!ShouldRenderLegendBand(layout) || IsTooNarrowForLegend(layout, chartWidth, 160D)) {
            return 0D;
        }

        List<int> legendIndexes = GetLegendSeriesIndexes(series);
        if (legendIndexes.Count == 0) {
            return 0D;
        }

        return GetLegendBandHeight(legendIndexes.Select(index => series[index].Name), chartWidth, layout, GetLegendKeyWidth(layout, series));
    }

    private static double GetCategoryLegendBandHeight(IReadOnlyList<string> categories, double chartWidth, OfficeChartLayout layout) {
        if (!ShouldRenderLegendBand(layout) || IsTooNarrowForLegend(layout, chartWidth, 160D)) {
            return 0D;
        }

        List<int> legendIndexes = GetCategoryLegendIndexes(categories, layout);
        if (legendIndexes.Count == 0) {
            return 0D;
        }

        return GetLegendBandHeight(legendIndexes.Select(index => categories[index]), chartWidth, layout);
    }

    // A placed band (one with a height) is drawn where its manual layout puts it, even over the plot.
    private static void AddSeriesLegendBand(OfficeDrawing drawing, IReadOnlyList<OfficeSeries> series, double x, double y, double width, OfficeChartStyle style, OfficeChartLayout layout, OfficeChartType chartKind = OfficeChartType.ColumnClustered, double? placedHeight = null) {
        if ((placedHeight.HasValue ? !layout.ShowLegend : !ShouldRenderLegendBand(layout)) || IsTooNarrowForLegend(layout, width, 48D)) {
            return;
        }

        List<int> legendIndexes = GetLegendSeriesIndexes(series);
        if (legendIndexes.Count == 0) {
            return;
        }

        AddLegendBand(
            drawing,
            legendIndexes.Select(index => string.IsNullOrWhiteSpace(series[index].Name) ? null : series[index].Name),
            x,
            y,
            width,
            style,
            layout,
            legendIndexes.Select(index => (OfficeColor?)GetSeriesColor(style, series, index)).ToList(),
            legendIndexes.Select(index => series[index].SeriesStyle).ToList(),
            legendIndexes.Select(index => UsesLineLegendSwatch(series[index], chartKind)).ToList(),
            GetLegendBandRows(placedHeight, layout),
            layout.PlotDetails?.OfficeAxisSteps == true ? legendIndexes.Select(index => series[index]).ToList() : null);
    }

    // An automatic band shows up to two rows; a placed band shows as many as its height holds.
    private static int GetLegendBandRows(double? placedHeight, OfficeChartLayout layout) =>
        placedHeight is double height ? Math.Max(1, (int)Math.Floor((height - 4D) / layout.LegendRowHeight.ToPoints())) : layout.PlotDetails?.MaximumLegendRows ?? 2;

    // Line series are keyed by a short stroke rather than a filled square, as in Office.
    private static bool UsesLineLegendSwatch(OfficeSeries series, OfficeChartType chartKind) {
        OfficeChartType kind = series.ChartType ?? chartKind;
        if (series.SeriesStyle != null) return false;
        return IsLineChart(kind) || IsRadarChart(kind) || IsScatterChart(kind) && kind != OfficeChartType.Bubble && series.ConnectLine;
    }

    private static void AddLegendSwatch(OfficeDrawing drawing, double x, double y, double size, OfficeColor color,
        OfficeChartPointStyle? style, bool line) {
        if (!line) {
            AddPointSwatch(drawing, x, y, size, color, style);
            return;
        }

        AddShape(drawing, OfficeShape.Line(0D, 0D, size, 0D), x, y + size / 2D, null, color, Math.Max(1.5D, Math.Min(2.5D, size / 4D)));
    }

    private static List<int> GetLegendSeriesIndexes(IReadOnlyList<OfficeSeries> series) {
        var indexes = new List<int>(series.Count);
        for (int i = 0; i < series.Count; i++) {
            if (series[i].ShowInLegend) {
                indexes.Add(i);
            }
        }

        return indexes;
    }

    private static void AddCategoryLegendBand(OfficeDrawing drawing, IReadOnlyList<string> categories, double x, double y, double width, OfficeChartStyle style, OfficeChartLayout layout, IReadOnlyList<OfficeColor?>? pointColors = null, IReadOnlyList<OfficeChartPointStyle?>? pointStyles = null, double? placedHeight = null) {
        if ((placedHeight.HasValue ? !layout.ShowLegend : !ShouldRenderLegendBand(layout)) || IsTooNarrowForLegend(layout, width, 48D)) {
            return;
        }

        List<int> legendIndexes = GetCategoryLegendIndexes(categories, layout);
        if (legendIndexes.Count == 0) {
            return;
        }

        AddLegendBand(
            drawing,
            legendIndexes.Select(index => categories[index]),
            x,
            y,
            width,
            style,
            layout,
            legendIndexes.Select(index => (OfficeColor?)GetPointColor(style, pointColors, index)).ToList(),
            pointStyles == null ? null : legendIndexes.Select(index => GetPointStyle(pointStyles, index)).ToList(),
            maximumRows: GetLegendBandRows(placedHeight, layout));
    }

    private static List<int> GetCategoryLegendIndexes(IReadOnlyList<string> categories, OfficeChartLayout layout) {
        var indexes = new List<int>(categories.Count);
        IReadOnlyCollection<int>? hiddenIndexes = layout.HiddenCategoryLegendIndexes;
        HashSet<int>? hiddenIndexSet = hiddenIndexes == null || hiddenIndexes.Count == 0
            ? null
            : hiddenIndexes as HashSet<int> ?? new HashSet<int>(hiddenIndexes);
        for (int i = 0; i < categories.Count; i++) {
            if (hiddenIndexSet != null && hiddenIndexSet.Contains(i)) {
                continue;
            }

            indexes.Add(i);
        }

        return indexes;
    }

    private static bool ShouldRenderLegendBand(OfficeChartLayout layout) =>
        layout.ShowLegend &&
        !layout.OverlayLegend &&
        (layout.LegendPosition == OfficeChartLegendPosition.Top || layout.LegendPosition == OfficeChartLegendPosition.Bottom);

    // A side legend takes a column beside the plot; overlaid also counts a legend drawn over the plot.
    private static bool ShouldRenderLegendSide(OfficeChartLayout layout, bool overlaid = false) =>
        layout.ShowLegend &&
        (overlaid || !layout.OverlayLegend) &&
        (layout.LegendPosition == OfficeChartLegendPosition.Left || layout.LegendPosition == OfficeChartLegendPosition.Right ||
         layout.LegendPosition == OfficeChartLegendPosition.TopRight);

    private static double GetLegendBandHeight(IEnumerable<string?> labels, double chartWidth, OfficeChartLayout layout, double? keyWidth = null) {
        int count = labels.Count();
        if (count == 0) {
            return 0D;
        }

        // A legend that is left out needs no room. A placed one is measured where it is drawn.
        if (layout.LegendLayout == null &&
            !FitsLegendEntry(layout, chartWidth, (keyWidth ?? layout.LegendSwatchSize.ToPoints()) + layout.LegendTextGap.ToPoints(), minimum: 0D)) return 0D;
        int columns = GetLegendBandColumns(labels, chartWidth, layout, keyWidth);
        int rows = Math.Min(GetLegendBandRows(null, layout), (int)Math.Ceiling(count / (double)Math.Max(1, columns)));
        return rows * layout.LegendRowHeight.ToPoints() + 4D;
    }

    private static void AddLegendBand(OfficeDrawing drawing, IEnumerable<string?> labels, double x, double y, double width, OfficeChartStyle style, OfficeChartLayout layout, IReadOnlyList<OfficeColor?>? pointColors = null, IReadOnlyList<OfficeChartPointStyle?>? pointStyles = null, IReadOnlyList<bool>? lineSwatches = null, int maximumRows = 2,
        IReadOnlyList<OfficeSeries>? officeEntries = null) {
        List<string?> labelList = labels.ToList();
        if (labelList.Count == 0) {
            return;
        }

        double keyWidth = officeEntries == null ? layout.LegendSwatchSize.ToPoints() : GetLegendKeyWidth(layout, officeEntries);
        if (!FitsLegendEntry(layout, width, keyWidth + layout.LegendTextGap.ToPoints(), minimum: 0D)) return;
        int columns = GetLegendBandColumns(labelList, width, layout, keyWidth);
        int visibleCount = (int)Math.Min(labelList.Count, (long)columns * maximumRows);
        ReportHiddenLegendEntries(layout, labelList.Count, visibleCount);
        // Entries sit together at their measured width instead of spreading across the chart:
        // a top legend starts at the left edge under the title, a bottom legend and those of Office charts are centred.
        double textOffset = keyWidth + layout.LegendTextGap.ToPoints();
        double measured = 0D;
        for (int i = 0; i < visibleCount; i++) {
            measured = Math.Max(measured, MeasureLegendText(GetLegendBandLabel(labelList, i, layout), layout));
        }
        double itemWidth = Math.Min(Math.Max(44D, width / Math.Max(1, columns)), Math.Max(24D, measured + textOffset + 12D));
        // The entries of one row in an Office chart follow each other closely; those of several rows stand below each other.
        double rowWidth = 0D;
        double[]? places = IsOfficeChart(layout) && columns >= labelList.Count ? GetLegendRow(labelList, layout, keyWidth, out rowWidth) : null;
        double rowHeight = layout.LegendRowHeight.ToPoints();
        int visibleRows = (int)Math.Ceiling(visibleCount / (double)Math.Max(1, columns));
        int usedColumns = Math.Min(columns, visibleCount);
        double blockWidth = places == null ? usedColumns * itemWidth : rowWidth;
        double blockLeft = layout.LegendPosition == OfficeChartLegendPosition.Top && layout.PlotDetails?.OfficeAxisSteps != true
            ? x
            : x + Math.Max(0D, (width - blockWidth) / 2D);
        AddLegendFrame(drawing, blockLeft - 2D, y - 2D, blockWidth + 4D, visibleRows * rowHeight + 4D, style);
        double swatchOffset = Math.Max(0D, (rowHeight - layout.LegendSwatchSize.ToPoints()) / 2D);
        for (int i = 0; i < visibleCount; i++) {
            int row = i / columns;
            int column = i % columns;
            string name = GetLegendBandLabel(labelList, i, layout);
            double itemX = blockLeft + (places == null ? column * itemWidth : places[i]);
            double textWidth = (places == null ? itemWidth : (i + 1 < places.Length ? places[i + 1] : rowWidth + layout.LegendFontSize.ToPoints()) - places[i]) - textOffset - 2D;
            double rowY = y + row * rowHeight;
            if (officeEntries != null) AddSeriesKey(drawing, officeEntries[i].ChartType ?? OfficeChartType.ColumnClustered, officeEntries[i],
                GetPointColor(style, pointColors, i), itemX, GetLegendKeyCenter(rowY, rowHeight, layout), layout.LegendFontSize.ToPoints(), HasLineKeys(layout, officeEntries));
            else AddLegendSwatch(drawing, itemX, rowY + swatchOffset, layout.LegendSwatchSize.ToPoints(), GetPointColor(style, pointColors, i), GetPointStyle(pointStyles, i),
                lineSwatches != null && i < lineSwatches.Count && lineSwatches[i]);
            AddChartText(drawing, name, itemX + textOffset, rowY, Math.Max(1D, textWidth), rowHeight, layout.LegendFontSize.ToPoints(), GetLegendTextColor(style), OfficeAlignment.Left, style, layout.LegendFontFamily, layout.LegendFontStyle);
        }
    }

    // The places of the entries of a legend in one row, and its width.
    private static double[] GetLegendRow(IReadOnlyList<string?> labels, OfficeChartLayout layout, double keyWidth, out double width) {
        var places = new double[labels.Count];
        double gap = LegendEntryGap * layout.LegendFontSize.ToPoints(), end = -gap;
        for (int index = 0; index < places.Length; index++) {
            places[index] = end + gap;
            end = places[index] + keyWidth + layout.LegendTextGap.ToPoints() + MeasureLegendText(GetLegendBandLabel(labels, index, layout), layout);
        }
        width = end;
        return places;
    }

    // Office leaves an entry without a name empty.
    private static string GetLegendBandLabel(IReadOnlyList<string?> labels, int index, OfficeChartLayout layout) =>
        IsOfficeChart(layout) ? labels[index] ?? string.Empty : string.IsNullOrWhiteSpace(labels[index])
            ? "Series " + (index + 1).ToString(CultureInfo.InvariantCulture)
            : labels[index]!;

    private static double MeasureLegendText(string label, OfficeChartLayout layout) {
        var font = new OfficeFontInfo(
            string.IsNullOrWhiteSpace(layout.LegendFontFamily) ? OfficeFontInfo.Default.FamilyName : layout.LegendFontFamily!,
            layout.LegendFontSize.ToPoints(), layout.LegendFontStyle ?? OfficeFontStyle.Regular);
        OfficeTextMeasurer measurer = OfficeTextMeasurer.Create(font);
        double measured = measurer.MeasureWidth(label, measurer.CreateStyle(font)) * OfficeTextMeasurer.PointsPerInch / OfficeTextMeasurer.DefaultDpi;
        // The estimate is too narrow for fixed-pitch fonts, whose characters are all 0.6 em wide.
        return OfficeTextMeasurer.GetFontFamilyWidthFactor(font) > 1.1D ? Math.Max(measured, 0.602D * font.Size * label.Length) : measured;
    }

    private static void AddLegendFrame(OfficeDrawing drawing, double x, double y, double width, double height, OfficeChartStyle style) {
        if (!style.LegendBackgroundColor.HasValue && !style.LegendBorderColor.HasValue) return;
        AddShape(drawing, OfficeShape.Rectangle(width, height), x, y,
            style.LegendBackgroundColor, style.LegendBorderColor,
            style.LegendBorderColor.HasValue ? style.LegendBorderWidth?.ToPoints() ?? 0.75D : 0D);
    }

    private static int GetLegendBandColumns(IEnumerable<string?> labels, double width, OfficeChartLayout layout, double? keyWidth = null) {
        if (IsOfficeChart(layout)) {
            string?[] entries = labels.ToArray();
            GetLegendRow(entries, layout, keyWidth ?? layout.LegendSwatchSize.ToPoints(), out double rowWidth);
            if (rowWidth <= width) return Math.Max(1, entries.Length);
        }
        double widest = 0D;
        int count = 0;
        foreach (string? label in labels) {
            count++;
            string name = string.IsNullOrWhiteSpace(label) ? "Series " + count.ToString(CultureInfo.InvariantCulture) : label!;
            widest = Math.Max(widest, layout.PlotDetails?.OfficeAxisSteps == true ? MeasureLegendText(name, layout) : Math.Min(92D, name.Length * 4.8D));
        }

        double itemWidth = Math.Max(48D, widest + (keyWidth ?? layout.LegendSwatchSize.ToPoints()) + layout.LegendTextGap.ToPoints() + 8D);
        return Math.Max(1, Math.Min(count, (int)Math.Floor(width / itemWidth)));
    }

    private static void AddCategoryAxisLabels(OfficeDrawing drawing, IReadOnlyList<string> categories, double plotLeft, double labelY, double plotWidth, OfficeChartStyle style, OfficeChartLayout layout, bool onTickMarks = false,
        Func<int, double>? raise = null) {
        if (categories.Count == 0) {
            return;
        }

        int stride = GetCategoryLabelStride(categories.Count, horizontalBars: false, layout);
        double slot = plotWidth / categories.Count;
        if (layout.PreventLabelOverlap) {
            // Thin the labels only when the widest one would not fit its step. Comparing with
            // the default label box instead dropped every other short label, such as "South"
            // and "West", even though all of them fitted their category slots.
            double widestLabel = 18D;
            for (int i = 0; i < categories.Count && i < 512; i++) {
                string label = FormatCategoryAxisLabel(categories[i], layout, i);
                if (!string.IsNullOrWhiteSpace(label)) widestLabel = Math.Max(widestLabel, MeasureAxisLabelWidth(label, layout) + 4D);
            }

            double minimumStep = Math.Min(layout.CategoryAxisLabelWidth.ToPoints(), widestLabel) + 2D;
            stride = EnsureLabelStride(stride, slot, minimumStep);
        }

        for (int i = 0; i < categories.Count; i += stride) {
            string label = FormatCategoryAxisLabel(categories[i], layout, i);
            if (string.IsNullOrWhiteSpace(label)) {
                continue;
            }

            double labelWidth = Math.Min(layout.CategoryAxisLabelWidth.ToPoints(), Math.Max(18D, slot * stride));
            // A label longer than the default box may use the rest of its category slot
            // instead of being cut, as in "Net Promoter Score" under a wide column.
            double measuredWidth = MeasureAxisLabelWidth(label, layout) + 4D;
            if (measuredWidth > labelWidth) labelWidth = Math.Max(labelWidth, Math.Min(measuredWidth, slot * stride - 2D));
            double centerX = onTickMarks
                ? GetCategoryPointX(plotLeft, categories.Count > 1 ? plotWidth / (categories.Count - 1) : 0D, i, categories.Count, layout)
                : GetCategorySlotCenterX(plotLeft, slot, i, categories.Count, layout);
            AddChartText(drawing, label, centerX - labelWidth / 2D, labelY - (raise?.Invoke(i) ?? 0D), labelWidth, GetAxisLabelBoxHeight(layout), layout.AxisLabelFontSize.ToPoints(), style.MutedTextColor, OfficeAlignment.Center, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
        }
    }

    private static void AddHorizontalCategoryAxisLabels(OfficeDrawing drawing, IReadOnlyList<string> categories, double plotTop, double plotHeight, double labelLeft, double labelWidth, OfficeAlignment alignment, OfficeChartStyle style, OfficeChartLayout layout,
        bool onTickMarks, OfficeChartCategoryLevels? joinedLevels) {
        if (categories.Count == 0) {
            return;
        }

        int stride = GetCategoryLabelStride(categories.Count, horizontalBars: true, layout);
        double slot = plotHeight / (onTickMarks ? categories.Count - 1 : categories.Count);
        if (layout.PreventLabelOverlap) {
            stride = EnsureLabelStride(stride, slot, layout.PlotDetails?.OfficeAxisSteps == true ? LeastLabelDistance * layout.AxisLabelFontSize.ToPoints() : 10D + 2D);
        }

        for (int i = 0; i < categories.Count; i += stride) {
            string label = FormatCategoryAxisLabel(categories[i], layout, i);
            if (layout.PlotDetails?.FitsLabelsInBars == true) label = ShortenName(label, labelWidth - AxisLabelHorizontalPadding, layout);
            IReadOnlyList<string>? joinedNames = joinedLevels == null ? null : GetJoinedNames(label, i, joinedLevels, slot, layout);
            if (joinedNames == null ? string.IsNullOrWhiteSpace(label) : joinedNames.Count == 0) {
                continue;
            }

            int categorySlot = GetHorizontalBarCategorySlotIndex(i, categories.Count, layout);
            double centerY = plotTop + slot * categorySlot + (onTickMarks ? 0D : slot / 2D);
            double labelHeight = GetAxisLabelBoxHeight(layout);
            if (joinedNames != null) {
                AddLabelLines(drawing, joinedNames, labelLeft, centerY - (labelHeight + (joinedNames.Count - 1) * GetLabelLineHeight(layout)) / 2D, labelWidth,
                    style.MutedTextColor, style, layout, alignment);
                continue;
            }
            AddChartText(drawing, label, labelLeft, centerY - labelHeight / 2D, labelWidth, labelHeight, layout.AxisLabelFontSize.ToPoints(), style.MutedTextColor, alignment, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
        }
    }

    private static void AddValueAxisLabels(OfficeDrawing drawing, ValueRange range, double plotTop, double plotHeight, double labelLeft, double labelWidth, OfficeAlignment alignment, OfficeChartStyle style, OfficeChartLayout layout, bool percentDefault) {
        style = WithValueAxisText(style, layout, horizontal: false);
        layout = WithValueAxisText(layout, horizontal: false);
        IReadOnlyList<double> ticks = GetValueAxisLabelTicks(range, layout.VerticalAxisMajorUnit);
        for (int i = ticks.Count - 1; i >= 0; i--) {
            double tick = ticks[i];
            double labelHeight = GetAxisLabelBoxHeight(layout);
            double y = ToPlotY(tick, range.Min, range.Max, plotTop, plotHeight) - labelHeight / 2D;
            AddChartText(drawing, FormatAxisLabel(GetAxisSourceValue(tick, layout, horizontal: false), layout, percentDefault, layout.VerticalAxisNumberFormat, layout.VerticalAxisDisplayUnitDivisor), labelLeft, y, labelWidth, labelHeight, layout.AxisLabelFontSize.ToPoints(), style.MutedTextColor, alignment, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
        }

        // The units label sits just clear of the top tick label. Beside the right edge it ends inside the chart.
        double unitWidth = Math.Max(labelWidth + 34D, GetUnitLabelWidth(layout.VerticalAxisDisplayUnitLabel, layout));
        if (alignment == OfficeAlignment.Left && layout.VerticalAxisDisplayUnitLabel is { } units)
            labelLeft = Math.Max(0D, Math.Min(labelLeft, drawing.Width - GetUnitLabelWidth(units, layout)));
        AddAxisDisplayUnitLabel(drawing, layout.VerticalAxisDisplayUnitLabel, labelLeft,
            Math.Max(0D, plotTop - GetUnitLabelRise(layout)), unitWidth, style, layout, alignment);
    }

    private static void AddHorizontalValueAxisLabels(OfficeDrawing drawing, ValueRange range, double plotLeft, double labelY, double plotWidth, double labelWidth, bool labelsAbovePlot, OfficeChartStyle style, OfficeChartLayout layout, bool percentDefault) {
        style = WithValueAxisText(style, layout, horizontal: true);
        layout = WithValueAxisText(layout, horizontal: true);
        double defaultWidth = labelWidth;
        List<double> ticks = GetValueAxisLabelTicks(range, layout.HorizontalAxisMajorUnit).ToList();
        string[] labels = ticks.Select(tick => FormatAxisLabel(GetAxisSourceValue(tick, layout, horizontal: true), layout, percentDefault, layout.HorizontalAxisNumberFormat, layout.HorizontalAxisDisplayUnitDivisor)).ToArray();
        // A long number, such as one of a logarithmic axis, may use the free room up to its neighbours. The first and the last label
        // of the plot start and end at their tick, so they reach further to the other side.
        double[] widths = labels.Select(label => MeasureAxisLabelWidth(label, layout) + 4D).ToArray();
        double Reach(int index, bool right) => ticks[index] <= range.Min ? right ? widths[index] - 2D : 2D
            : ticks[index] >= range.Max ? right ? 2D : widths[index] - 2D : widths[index] / 2D;
        for (int i = 1; i < ticks.Count; i++) {
            double distance = Math.Abs(ToPlotX(ticks[i], range.Min, range.Max, plotLeft, plotWidth) - ToPlotX(ticks[i - 1], range.Min, range.Max, plotLeft, plotWidth));
            if (Reach(i - 1, right: true) + Reach(i, right: false) <= distance) continue;
            widths[i - 1] = Math.Min(widths[i - 1], defaultWidth);
            widths[i] = Math.Min(widths[i], defaultWidth);
        }
        for (int i = 0; i < ticks.Count; i++) {
            double tick = ticks[i], x = ToPlotX(tick, range.Min, range.Max, plotLeft, plotWidth);
            labelWidth = Math.Max(defaultWidth, widths[i]);
            OfficeAlignment alignment = tick <= range.Min
                ? OfficeAlignment.Left
                : tick >= range.Max
                    ? OfficeAlignment.Right
                    : OfficeAlignment.Center;
            double textLeft = tick <= range.Min
                ? Math.Max(0D, x - 2D)
                : tick >= range.Max
                    ? Math.Max(0D, x - labelWidth + 2D)
                    : Math.Max(0D, x - labelWidth / 2D);
            AddChartText(drawing, labels[i], textLeft, labelY, labelWidth, GetAxisLabelBoxHeight(layout), layout.AxisLabelFontSize.ToPoints(), style.MutedTextColor, alignment, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
        }

        double unitWidth = Math.Max(58D, GetUnitLabelWidth(layout.HorizontalAxisDisplayUnitLabel, layout)), unitRow = GetUnitRowHeight(layout.AxisLabelFontSize.ToPoints());
        AddAxisDisplayUnitLabel(drawing, layout.HorizontalAxisDisplayUnitLabel, plotLeft + plotWidth - unitWidth, labelsAbovePlot ? labelY - unitRow : labelY + unitRow, unitWidth, style, layout, OfficeAlignment.Right);
    }

    // How far the units label of a vertical axis reaches above the plot, and what that is beyond the room of 10-point labels.
    private static double GetUnitLabelRise(OfficeChartLayout layout) =>
        GetAxisLabelBoxHeight(layout) / 2D + Math.Max(9D, Math.Max(5D, layout.AxisLabelFontSize.ToPoints() - 0.2D) + 3D) + 1D;

    private static double GetExtraUnitLabelHeight(OfficeChartLayout layout) => Math.Max(0D, GetUnitLabelRise(layout) - 20.3D);

    // The row of a display unit beyond the labels of a horizontal axis, and the room its name needs, bold or not.
    private static double GetUnitRowHeight(double fontSize) => Math.Max(11D, 1.25D * fontSize);

    private static double GetUnitLabelWidth(string? unit, OfficeChartLayout layout) => unit == null ? 0D : 1.15D * MeasureAxisLabelWidth(unit, layout) + 4D;

    private static void AddAxisDisplayUnitLabel(OfficeDrawing drawing, string? label, double x, double y, double width, OfficeChartStyle style, OfficeChartLayout layout, OfficeAlignment alignment) {
        if (string.IsNullOrWhiteSpace(label)) {
            return;
        }

        double fontSize = Math.Max(5D, layout.AxisLabelFontSize.ToPoints() - 0.2D);
        AddChartText(drawing, label!, x, y, Math.Max(1D, width), Math.Max(9D, fontSize + 3D), fontSize, style.MutedTextColor, alignment, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
    }

    private static bool HasHorizontalAxisTitle(OfficeChartType chartKind, OfficeChartLayout layout) =>
        IsBarChart(chartKind)
            ? layout.ShowValueAxis && !string.IsNullOrWhiteSpace(layout.ValueAxisTitle)
            : layout.ShowCategoryAxis && !string.IsNullOrWhiteSpace(layout.CategoryAxisTitle);

    private static bool HasVerticalAxisTitle(OfficeChartType chartKind, OfficeChartLayout layout) =>
        IsBarChart(chartKind)
            ? layout.ShowCategoryAxis && !string.IsNullOrWhiteSpace(layout.CategoryAxisTitle)
            : layout.ShowValueAxis && !string.IsNullOrWhiteSpace(layout.ValueAxisTitle);

    private static double GetAxisTitleFontSize(OfficeChartLayout layout) =>
        layout.AxisTitleFontSize?.ToPoints() ?? Math.Min(8.5D, Math.Max(layout.AxisLabelFontSize.ToPoints() + 0.7D, layout.AxisLabelFontSize.ToPoints()));

    // The distance between the lines of an axis title, as a share of its font size.
    private const double AxisTitleLineHeight = 1.17D;

    private static string[] GetAxisTitleLines(string title) {
        if (title.Length > 16384 || title.Count(c => c == '\n') >= 256) {
            ReportRenderApproximation("Axis title", "An oversized chart axis title was shortened to its first line.");
            int end = title.IndexOf('\n', 0, Math.Min(title.Length, 256));
            if (end < 0) end = Math.Min(title.Length, 256);
            if (end > 0 && char.IsHighSurrogate(title[end - 1])) end--;
            return new[] { title.Substring(0, end).TrimEnd('\r') + "…" };
        }
        return title.Replace("\r", string.Empty).Split('\n');
    }

    private static string? GetHorizontalAxisTitle(OfficeChartType chartKind, OfficeChartLayout layout) =>
        IsBarChart(chartKind) ? layout.ValueAxisTitle : layout.CategoryAxisTitle;

    private static string? GetVerticalAxisTitle(OfficeChartType chartKind, OfficeChartLayout layout) =>
        IsBarChart(chartKind) ? layout.CategoryAxisTitle : layout.ValueAxisTitle;

    private static double GetAxisTitleBandHeight(OfficeChartLayout layout, string? title) =>
        Math.Max(12D, GetAxisTitleFontSize(layout) + 4D) +
            (GetAxisTitleLines(title ?? string.Empty).Length - 1) * AxisTitleLineHeight * GetAxisTitleFontSize(layout);

    private static double GetAxisLabelBoxHeight(OfficeChartLayout layout) =>
        Math.Max(10D, layout.AxisLabelFontSize.ToPoints() + 3D);

    private static void AddAxisTitles(
        OfficeDrawing drawing,
        string? verticalTitle,
        string? horizontalTitle,
        double plotLeft,
        double plotTop,
        double plotBottomY,
        double plotWidth,
        double plotHeight,
        OfficeChartStyle style,
        OfficeChartLayout layout,
        double verticalTitleBandLeft,
        double? horizontalCenter = null) {
        double titleFontSize = GetAxisTitleFontSize(layout);
        double titleHeight = Math.Max(10D, titleFontSize + 2D);
        string? axisTitleFontFamily = layout.AxisTitleFontFamily ?? layout.AxisTextFontFamily;
        OfficeFontStyle? axisTitleFontStyle = layout.AxisTitleFontStyle ?? layout.AxisTextFontStyle;
        OfficeColor axisTitleColor = style.AxisTitleColor ?? style.MutedTextColor;
        if (!string.IsNullOrWhiteSpace(verticalTitle)) {
            AddVerticalAxisTitle(drawing, verticalTitle!, verticalTitleBandLeft, plotTop, plotHeight, titleFontSize,
                axisTitleColor, style, axisTitleFontFamily, axisTitleFontStyle);
        }

        if (!string.IsNullOrWhiteSpace(horizontalTitle)) {
            double titleY = plotBottomY + 20D;
            string[] lines = GetAxisTitleLines(horizontalTitle!);
            double lineHeight = AxisTitleLineHeight * titleFontSize;
            double linesHeight = titleHeight + (lines.Length - 1) * lineHeight;
            if (titleY + linesHeight > drawing.Height) {
                titleY = Math.Max(0D, drawing.Height - linesHeight);
            }

            // A title that leaves the page beside its middle moves back onto it.
            double left = 8D, width = Math.Max(1D, drawing.Width - 16D);
            if (horizontalCenter is double center) {
                OfficeChartLayout text = WithAxisTitleText(layout, style);
                width = Math.Min(width, lines.Max(line => MeasureAxisLabelWidth(line, text)) + 4D);
                left = Math.Max(0D, Math.Min(drawing.Width - width, center - width / 2D));
            }
            for (int line = 0; line < lines.Length; line++)
                AddChartText(drawing, lines[line], left, titleY + line * lineHeight, width, titleHeight, titleFontSize, axisTitleColor, OfficeAlignment.Center, style, axisTitleFontFamily, axisTitleFontStyle);
        }
    }

    // Draws a title rotated a quarter turn counter-clockwise, centred on the plot height in a
    // band whose left edge is bandLeft, as Office draws vertical axis titles. The unrotated
    // layout box starts at the band's top-left corner, or further left where it would leave the
    // drawing, so it stays inside for every exporter; the turning point lands it in the band.
    private static void AddVerticalAxisTitle(OfficeDrawing drawing, string title, double bandLeft, double plotTop,
        double plotHeight, double fontSize, OfficeColor color, OfficeChartStyle style, string? fontFamily,
        OfficeFontStyle? fontStyle) {
        if (string.IsNullOrWhiteSpace(title)) return;
        double band = Math.Min(Math.Max(10D, fontSize + 2D), drawing.Height);
        double top = Math.Max(0D, plotTop);
        string[] lines = GetAxisTitleLines(title);
        double[] lefts = lines.Select((_, line) => Math.Max(0D, Math.Min(bandLeft + line * AxisTitleLineHeight * fontSize, drawing.Width - band))).ToArray();
        double length = Math.Min(Math.Max(1D, plotHeight), Math.Min(drawing.Width, drawing.Height - top));
        if (length < 1D || top + band > drawing.Height) return;
        for (int line = 0; line < lines.Length; line++) {
            if (string.IsNullOrWhiteSpace(lines[line])) continue;
            double boxLeft = Math.Min(lefts[line], drawing.Width - length);
            AddLabelText(
                drawing,
                lines[line],
                boxLeft,
                top,
                length,
                band,
                new OfficeFontInfo(string.IsNullOrWhiteSpace(fontFamily) ? style.FontFamily : fontFamily!, fontSize, fontStyle ?? OfficeFontStyle.Regular),
                color,
                OfficeAlignment.Center,
                band,
                rotationDegrees: -90D,
                rotationCenterX: (lefts[line] + boxLeft + length) / 2D,
                rotationCenterY: top + (boxLeft + length - lefts[line]) / 2D);
        }
    }

    // How far outside the radar web a category label's centre sits.
    private const double RadarCategoryLabelOffset = 13D;

    private static void AddRadarCategoryLabels(OfficeDrawing drawing, IReadOnlyList<string> categories, double centerX, double centerY, double radius, OfficeChartStyle style, OfficeChartLayout layout) {
        if (categories.Count == 0) {
            return;
        }

        int stride = Math.Max(1, (int)Math.Ceiling(categories.Count / (double)layout.MaxRadarCategoryLabels));
        if (layout.PreventLabelOverlap) {
            double circumferenceStep = Math.PI * 2D * Math.Max(1D, radius + RadarCategoryLabelOffset) / categories.Count;
            stride = EnsureLabelStride(stride, circumferenceStep, layout.RadarCategoryLabelWidth.ToPoints() * 0.7D);
        }

        // Names may use the drawing, or the outer plot area that also has to hold them.
        double leftLimit = 0D, rightLimit = drawing.Width;
        if (layout.PlotAreaLayout is { Target: OfficeChartLayoutTarget.Outer } plotArea) {
            double reserved = 2D * (radius + RadarCategoryLabelOffset) + layout.RadarCategoryLabelWidth.ToPoints();
            double half = plotArea.Resolve(horizontal: true, drawing.Width, centerX - reserved / 2D, reserved).Size / 2D;
            leftLimit = Math.Max(leftLimit, centerX - half);
            rightLimit = Math.Min(rightLimit, centerX + half);
        }

        for (int i = 0; i < categories.Count; i += stride) {
            string label = layout.PlotDetails?.OfficeAxisSteps == true ? FormatCategoryAxisLabel(categories[i], layout, i) : categories[i];
            if (string.IsNullOrWhiteSpace(label)) {
                continue;
            }

            double angle = -Math.PI / 2D + Math.PI * 2D * i / categories.Count;
            double labelWidth = layout.RadarCategoryLabelWidth.ToPoints();
            double labelHeight = GetAxisLabelBoxHeight(layout);
            double x = centerX + Math.Cos(angle) * (radius + RadarCategoryLabelOffset) - labelWidth / 2D;
            double y = centerY + Math.Sin(angle) * (radius + RadarCategoryLabelOffset) - labelHeight / 2D;
            OfficeAlignment alignment = Math.Cos(angle) < -0.25D
                ? OfficeAlignment.Right
                : Math.Cos(angle) > 0.25D
                    ? OfficeAlignment.Left
                    : OfficeAlignment.Center;
            // A longer name reaches further out from the web, as in Office.
            double extra = MeasureAxisLabelWidth(label, layout) + 1D - labelWidth;
            if (extra > 0D) {
                double left = alignment == OfficeAlignment.Left ? 0D : alignment == OfficeAlignment.Right ? extra : extra / 2D;
                double right = Math.Min(extra - left, Math.Max(0D, rightLimit - x - labelWidth));
                left = Math.Min(left, Math.Max(0D, x - leftLimit));
                // A centred name keeps its middle.
                if (alignment == OfficeAlignment.Center) left = right = Math.Min(left, right);
                x -= left;
                labelWidth += left + right;
            }
            AddChartText(drawing, label, x, y, labelWidth, labelHeight, layout.AxisLabelFontSize.ToPoints(), style.MutedTextColor, alignment, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
        }
    }

    private static ValueRange GetCartesianValueRange(OfficeChartSnapshot snapshot) {
        if (HasMixedCartesianSeriesKinds(snapshot)) {
            return GetMixedCartesianValueRange(snapshot);
        }

        if (IsScatterChart(snapshot.ChartType)) {
            return GetFiniteSeriesRange(snapshot.Data.Series);
        }

        if (IsPercentStackedLineChart(snapshot.ChartType) || IsPercentStackedAreaChart(snapshot.ChartType) || IsPercentStackedBarOrColumnChart(snapshot.ChartType)) {
            return GetPercentStackedSeriesRange(snapshot.Data.Series, snapshot.Data.Categories.Count);
        }

        if (IsStackedLineChart(snapshot.ChartType) || IsStackedAreaChart(snapshot.ChartType) || IsStackedBarOrColumnChart(snapshot.ChartType)) {
            return GetStackedSeriesRange(snapshot.Data.Series, snapshot.Data.Categories.Count, MayLeaveOutZero(snapshot.Layout));
        }

        return GetBaselineRange(GetFiniteSeriesRange(snapshot.Data.Series), IsOfficeChart(snapshot.Layout));
    }

    private static ValueRange GetCartesianValueRange(OfficeChartSnapshot snapshot, OfficeChartLayout layout, bool horizontalValueAxis) =>
        ApplyValueAxisScale(GetCartesianValueRange(snapshot), layout, horizontalValueAxis);

    private static ValueRange GetMixedCartesianValueRange(OfficeChartSnapshot snapshot,
        OfficeChartAxisGroup? axisGroup = null) {
        int categoryCount = snapshot.Data.Categories.Count;
        var ranges = new List<ValueRange>();

        AddSeriesRange(
            ranges,
            snapshot.Data.Series.Where(series => ShouldRenderSeriesAsBarOrColumn(snapshot, series) &&
                (!axisGroup.HasValue || series.AxisGroup == axisGroup.Value)).ToList(),
            categoryCount,
            kind => IsStackedBarOrColumnChart(kind),
            kind => IsPercentStackedBarOrColumnChart(kind),
            snapshot);
        AddSeriesRange(
            ranges,
            GetRenderableAreaSeries(snapshot).Where(item =>
                !axisGroup.HasValue || item.Series.AxisGroup == axisGroup.Value).Select(item => item.Series).ToList(),
            categoryCount,
            kind => IsStackedAreaChart(kind),
            kind => IsPercentStackedAreaChart(kind),
            snapshot);
        AddSeriesRange(
            ranges,
            GetRenderableLineSeries(snapshot).Where(item =>
                !axisGroup.HasValue || item.Series.AxisGroup == axisGroup.Value).Select(item => item.Series).ToList(),
            categoryCount,
            kind => IsStackedLineChart(kind),
            kind => IsPercentStackedLineChart(kind),
            snapshot);

        List<OfficeSeries> scatterSeries = GetRenderableScatterSeries(snapshot).Where(item =>
            !axisGroup.HasValue || item.Series.AxisGroup == axisGroup.Value).Select(item => item.Series).ToList();
        if (scatterSeries.Count > 0) {
            ranges.Add(GetFiniteSeriesRange(scatterSeries));
        }

        if (ranges.Count == 0) {
            return new ValueRange(0D, 1D);
        }

        return UnionRanges(ranges);
    }

    private static void AddSeriesRange(
        List<ValueRange> ranges,
        IReadOnlyList<OfficeSeries> series,
        int categoryCount,
        Func<OfficeChartType, bool> isStacked,
        Func<OfficeChartType, bool> isPercentStacked,
        OfficeChartSnapshot snapshot) {
        if (series.Count == 0) {
            return;
        }

        foreach (IGrouping<OfficeChartType, OfficeSeries> group in series.GroupBy(item => GetEffectiveSeriesKind(snapshot, item))) {
            List<OfficeSeries> groupedSeries = group.ToList();
            if (isPercentStacked(group.Key)) {
                ranges.Add(GetPercentStackedSeriesRange(groupedSeries, categoryCount));
            } else if (isStacked(group.Key)) {
                ranges.Add(GetStackedSeriesRange(groupedSeries, categoryCount, MayLeaveOutZero(snapshot.Layout)));
            } else {
                ranges.Add(GetBaselineRange(GetFiniteSeriesRange(groupedSeries), IsOfficeChart(snapshot.Layout)));
            }
        }
    }

    // The axis of a chart read from a file turns to scientific notation sooner than its data labels do.
    private static string FormatAxisLabel(double value, OfficeChartLayout layout, bool percentDefault, string? numberFormat, double? displayUnitDivisor) =>
        FormatAxisValue(value, layout, percentDefault, numberFormat, displayUnitDivisor, scientificFrom: 1E9D);

    private static string FormatAxisValue(double value, OfficeChartLayout layout, bool percentDefault, string? numberFormat = null, double? displayUnitDivisor = null,
        double scientificFrom = 1E11D) {
        double displayValue = displayUnitDivisor.HasValue ? value / displayUnitDivisor.Value : value;
        if (TryFormatDataLabelValue(displayValue, numberFormat ?? layout.AxisNumberFormat, out string? formatted, layout.PlotDetails?.Date1904 == true)) {
            return formatted!;
        }

        // A percentage axis read from a file has a percentage format unless it stores another one.
        if (percentDefault && layout.PlotDetails?.OfficeAxisSteps != true) {
            return displayValue.ToString("0.#%", LabelCulture);
        }

        double abs = Math.Abs(displayValue);
        // A chart read from a file shows General numbers with up to ten digits and nine decimals, or eleven digits without decimals, as Office does.
        if (layout.PlotDetails?.OfficeAxisSteps == true) {
            // Longer values, and those too small for nine decimals, keep their digits in scientific notation.
            bool fits = abs < scientificFrom && (abs >= 1E-4 || Math.Abs(Math.Round(abs, 9) - abs) <= abs * 1E-6);
            if (fits && abs >= 10D) displayValue = Math.Round(displayValue, Math.Max(0, 9 - (int)Math.Floor(Math.Log10(abs))));
            return displayValue.ToString(fits ? "0.#########" : "0.#####E+00", LabelCulture);
        }
        if (abs >= 1000D) {
            return (displayValue / 1000D).ToString("0.#", LabelCulture) + "k";
        }

        return displayValue.ToString("G6", LabelCulture);
    }

    // Labels of a chart read from a file without a format for the axis each follow their own cell.
    private static string FormatCategoryAxisLabel(string label, OfficeChartLayout layout, int index) {
        string? format = string.IsNullOrWhiteSpace(layout.CategoryAxisNumberFormat) ? layout.PlotDetails?.CategoryFormats?[index] : layout.CategoryAxisNumberFormat;
        return FormatCategory(label, format, layout);
    }

    private static string FormatCategory(string label, string? format, OfficeChartLayout layout) {
        if (string.IsNullOrWhiteSpace(format)) {
            return label;
        }

        if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(label, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double value))
            return label;
        return TryFormatDataLabelValue(value, format, out string? formatted, layout.PlotDetails?.Date1904 == true)
            ? formatted!
            : label;
    }

    // Data labels and legends name a category in the format of its cell, whatever the axis shows.
    private static IReadOnlyList<string> FormatCategoryNames(OfficeChartSnapshot snapshot, OfficeChartLayout layout) =>
        layout.PlotDetails?.CategoryFormats is not { } formats ? snapshot.Data.Categories
            : snapshot.Data.Categories.Select((name, index) => FormatCategory(name, formats[index], layout)).ToArray();

    // The names of scatter points are X values, which are formatted already.
    private static string FormatLabelCategory(OfficeChartLayout layout, string category, OfficeSeries series, int pointIndex) =>
        series.XValues != null || !layout.ShowDataLabelCategoryNames ? category
            : FormatCategory(category, layout.PlotDetails?.CategoryFormats?[pointIndex], layout);

    // A label of a chart read from a file shows the format of its cell unless it has its own, and counts in the display units of its axis.
    private static string FormatSourceLabelValue(OfficeChartLayout layout, OfficeSeries series, double value, int pointIndex) {
        if (!IsOfficeChart(layout))
            return TryFormatDataLabelValue(value, layout.DataLabelNumberFormat, out string? text, layout.PlotDetails?.Date1904 == true)
                ? text! : FormatDataLabelValue(value, layout.DataLabelNumberFormat);
        double? divisor = series.AxisGroup == OfficeChartAxisGroup.Secondary ? layout.SecondaryValueAxis?.DisplayUnitDivisor
            : layout.VerticalAxisDisplayUnitDivisor ?? (series.XValues == null ? layout.HorizontalAxisDisplayUnitDivisor : null);
        // Beside a percentage the label's own format belongs to that percentage.
        string? own = layout.ShowDataLabelPercentages ? null : layout.DataLabelNumberFormat;
        return FormatAxisValue(value, layout, percentDefault: false, own ?? series.LineDetails?.ValueFormats?[pointIndex] ?? "General", divisor);
    }

    private static string FormatDataLabel(OfficeChartLayout layout, string category, OfficeSeries series,
        double value, double total, double? percentageRatio = null, int pointIndex = -1) {
        value = GetSourceSeriesValue(series, pointIndex, value);
        var parts = new List<string>(4);
        if (layout.ShowDataLabelSeriesNames && !string.IsNullOrWhiteSpace(series.Name)) {
            parts.Add(series.Name);
        }

        if (layout.ShowDataLabelCategoryNames && !string.IsNullOrWhiteSpace(category)) {
            parts.Add(category);
        }

        if (layout.ShowDataLabelValues) {
            parts.Add(FormatSourceLabelValue(layout, series, value, pointIndex));
        }

        if (layout.ShowDataLabelBubbleSizes && series.BubbleSizes != null && pointIndex >= 0 && pointIndex < series.BubbleSizes.Count) {
            parts.Add(FormatAxisValue(series.BubbleSizes[pointIndex], layout, percentDefault: false,
                layout.DataLabelNumberFormat ?? series.LineDetails?.SizeFormats?[pointIndex] ?? "General"));
        }

        if (layout.ShowDataLabelPercentages) {
            double ratio = percentageRatio ?? (total > 0D && !double.IsNaN(value) && !double.IsInfinity(value)
                ? Math.Max(0D, value) / total
                : 0D);
            parts.Add(FormatDataLabelPercent(ratio, layout.DataLabelNumberFormat ?? (layout.PlotDetails?.OfficeAxisSteps == true ? "0%" : null)));
        }

        return string.Join(layout.DataLabelSeparator, parts);
    }

    private static bool ShouldShowDataLabel(OfficeChartLayout layout, int seriesIndex, int pointIndex) {
        if (!layout.ShowDataLabels) {
            return false;
        }

        if (layout.HidesDataLabelPoint(seriesIndex, pointIndex) ||
            _renderPassHiddenLabels?.Contains((seriesIndex, pointIndex)) == true) {
            return false;
        }

        if (layout.HasDataLabelPointSelection(seriesIndex)) {
            return layout.IncludesDataLabelPoint(seriesIndex, pointIndex);
        }

        return layout.IncludesDataLabelSeries(seriesIndex);
    }

    private static string FormatDataLabelValue(double value, string? numberFormat) {
        if (TryFormatDataLabelValue(value, numberFormat, out string? formatted)) {
            return formatted!;
        }

        double rounded = Math.Round(value);
        if (Math.Abs(value - rounded) < 0.0000001D) {
            return rounded.ToString("0", LabelCulture);
        }

        return value.ToString("0.##", LabelCulture);
    }

    // Chart caches hold spreadsheet values, so labels use the spreadsheet cell formatter: sections and
    // conditions, colour and currency tags, fractions, exponents, and 1900-system dates and times.
    private static bool TryFormatDataLabelValue(double value, string? numberFormat, out string? formatted, bool date1904 = false) {
        formatted = null;
        if (string.IsNullOrWhiteSpace(numberFormat) ||
            string.Equals(numberFormat, "General", StringComparison.OrdinalIgnoreCase) ||
            numberFormat!.Length > OfficeChartLayout.MaxNumberFormatLength ||
            double.IsNaN(value) ||
            double.IsInfinity(value)) {
            return false;
        }

        formatted = OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.FormatChartFraction(value, numberFormat, LabelCulture) ??
            OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.FormatSerialValue(value,
            OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.ReplaceEraYears(numberFormat), LabelCulture, date1904);
        return formatted != null;
    }

    private static string FormatDataLabelPercent(double ratio, string? numberFormat) =>
        TryFormatDataLabelValue(ratio, numberFormat, out string? formatted)
            ? formatted!
            : ratio.ToString("0.#%", LabelCulture);

    private static void AddVerticalDataLabel(
        OfficeDrawing drawing,
        OfficeChartLayout layout,
        OfficeChartStyle style,
        string category,
        OfficeSeries series,
        double value,
        double total,
        double centerX,
        double barTop,
        double barBottom,
        int seriesIndex,
        int pointIndex,
        bool? growsForward = null) {
        if (!ShouldShowDataLabel(layout, seriesIndex, pointIndex)) {
            return;
        }

        string label = FormatDataLabel(layout, FormatLabelCategory(layout, category, series, pointIndex), series, value, total, pointIndex: pointIndex);
        // A bar grows away from its baseline, which an axis crossing can move off zero.
        bool forward = growsForward ?? value >= 0D;
        if (string.IsNullOrWhiteSpace(label)) {
            return;
        }

        (double labelWidth, double labelHeight) = GetDataLabelSize(label, layout);
        double barCenterY = (barTop + barBottom) / 2D;
        double x = centerX - labelWidth / 2D;
        double y = layout.DataLabelPosition switch {
            OfficeChartDataLabelPosition.Center => barCenterY - labelHeight / 2D,
            OfficeChartDataLabelPosition.InsideEnd => forward ? barTop + 1D : barBottom - labelHeight - 1D,
            OfficeChartDataLabelPosition.InsideBase => forward ? barBottom - labelHeight - 1D : barTop + 1D,
            OfficeChartDataLabelPosition.Bottom => barBottom + 1D,
            OfficeChartDataLabelPosition.Left or OfficeChartDataLabelPosition.Right => barCenterY - labelHeight / 2D,
            _ => forward ? barTop - labelHeight - 1D : barBottom + 1D
        };
        if (layout.DataLabelPosition == OfficeChartDataLabelPosition.Left) {
            x = centerX - labelWidth - 4D;
        } else if (layout.DataLabelPosition == OfficeChartDataLabelPosition.Right) {
            x = centerX + 4D;
        }

        AddDataLabel(drawing, layout, style, label, x, y, labelWidth, labelHeight, OfficeAlignment.Center);
    }

    private static void AddHorizontalDataLabel(
        OfficeDrawing drawing,
        OfficeChartLayout layout,
        OfficeChartStyle style,
        string category,
        OfficeSeries series,
        double value,
        double total,
        double barLeft,
        double barRight,
        double barTop,
        double barBottom,
        int seriesIndex,
        int pointIndex,
        bool? growsForward = null) {
        if (!ShouldShowDataLabel(layout, seriesIndex, pointIndex)) {
            return;
        }

        string label = FormatDataLabel(layout, FormatLabelCategory(layout, category, series, pointIndex), series, value, total, pointIndex: pointIndex);
        // A bar grows away from its baseline, which an axis crossing can move off zero.
        bool forward = growsForward ?? value >= 0D;
        if (string.IsNullOrWhiteSpace(label)) {
            return;
        }

        (double labelWidth, double labelHeight) = GetDataLabelSize(label, layout);
        double centerX = (barLeft + barRight) / 2D;
        double centerY = (barTop + barBottom) / 2D;
        double x = layout.DataLabelPosition switch {
            OfficeChartDataLabelPosition.Center => centerX - labelWidth / 2D,
            OfficeChartDataLabelPosition.InsideEnd => forward ? barRight - labelWidth - 2D : barLeft + 2D,
            OfficeChartDataLabelPosition.InsideBase => forward ? barLeft + 2D : barRight - labelWidth - 2D,
            OfficeChartDataLabelPosition.Left => barLeft - labelWidth - 2D,
            _ => forward ? barRight + 2D : barLeft - labelWidth - 2D
        };
        double y = layout.DataLabelPosition switch {
            OfficeChartDataLabelPosition.Top => barTop - labelHeight - 1D,
            OfficeChartDataLabelPosition.Bottom => barBottom + 1D,
            _ => centerY - labelHeight / 2D
        };
        OfficeAlignment alignment = layout.DataLabelPosition == OfficeChartDataLabelPosition.Center
            ? OfficeAlignment.Center
            : forward ? OfficeAlignment.Left : OfficeAlignment.Right;
        AddDataLabel(drawing, layout, style, label, x, y, labelWidth, labelHeight, alignment);
    }

    private static void AddPointDataLabel(
        OfficeDrawing drawing,
        OfficeChartLayout layout,
        OfficeChartStyle style,
        string category,
        OfficeSeries series,
        double value,
        double total,
        double x,
        double y,
        int seriesIndex,
        int pointIndex) {
        if (!ShouldShowDataLabel(layout, seriesIndex, pointIndex)) {
            return;
        }

        string label = FormatDataLabel(layout, FormatLabelCategory(layout, category, series, pointIndex), series, value, total, pointIndex: pointIndex);
        if (string.IsNullOrWhiteSpace(label)) {
            return;
        }

        (double labelWidth, double labelHeight) = GetDataLabelSize(label, layout);
        double labelX = layout.DataLabelPosition switch {
            OfficeChartDataLabelPosition.Left => x - labelWidth - 4D,
            OfficeChartDataLabelPosition.Right or OfficeChartDataLabelPosition.OutsideEnd => x + 4D,
            _ => x - labelWidth / 2D
        };
        double labelY = layout.DataLabelPosition switch {
            OfficeChartDataLabelPosition.Center => y - labelHeight / 2D,
            OfficeChartDataLabelPosition.Bottom => y + 4D,
            OfficeChartDataLabelPosition.Left or OfficeChartDataLabelPosition.Right => y - labelHeight / 2D,
            _ => value >= 0D ? y - labelHeight - 4D : y + 4D
        };
        AddDataLabel(drawing, layout, style, label, labelX, labelY, labelWidth, labelHeight, OfficeAlignment.Center);
    }

    private static (double Width, double Height) GetDataLabelSize(string label, OfficeChartLayout layout) {
        double labelWidth = Math.Min(84D, Math.Max(22D, label.Length * layout.DataLabelFontSize.ToPoints() * 0.52D + 12D));
        double labelHeight = Math.Max(12D, layout.DataLabelFontSize.ToPoints() + 6D);
        return (labelWidth, labelHeight);
    }

    private static bool HasVisibleDataLabelBox(OfficeChartStyle style) => style.DataLabelFillColor is { A: > 0 } || style.DataLabelBorderColor is { A: > 0 };

    private static void AddDataLabel(
        OfficeDrawing drawing,
        OfficeChartLayout layout,
        OfficeChartStyle style,
        string label,
        double x,
        double y,
        double width,
        double height,
        OfficeAlignment alignment,
        OfficeColor? fallbackTextColor = null) {
        if (!HasVisibleDataLabelBox(style)) {
            // Without a visible label box the text frame hugs the text, so neighbouring labels
            // only count as overlapping when their text does.
            double textWidth = Math.Min(width, MeasureDataLabelText(label, layout) + 3D);
            double textHeight = Math.Min(height, layout.DataLabelFontSize.ToPoints() + 4D);
            x = alignment switch {
                OfficeAlignment.Left => x,
                OfficeAlignment.Right => x + width - textWidth,
                _ => x + (width - textWidth) / 2D
            };
            y += (height - textHeight) / 2D;
            width = textWidth;
            height = textHeight;
        }

        double fittedX = FitDataLabelX(drawing, x, width);
        double fittedY = FitDataLabelY(drawing, y, height);
        if (layout.PreventLabelOverlap) fittedY = AvoidDataLabelCollision(drawing, fittedX, fittedY, width, height);
        AddDataLabelBox(drawing, style, fittedX, fittedY, width, height);
        AddChartText(drawing, label, fittedX, fittedY, width, height, layout.DataLabelFontSize.ToPoints(), GetDataLabelTextColor(style, fallbackTextColor ?? style.TextColor), alignment, style, layout.DataLabelFontFamily, layout.DataLabelFontStyle);
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<OfficeDrawing, List<ChartLabelBounds>> PlacedDataLabels = new();

    // Labels placed while one chart renders. Series may draw their labels into clipped
    // sub-drawings, so the registry belongs to the render pass rather than to one drawing.
    [ThreadStatic] private static List<ChartLabelBounds>? _renderPassLabels;

    // Points whose labels this render pass hides: beyond an explicit axis maximum, or an empty area cell drawn at zero.
    [ThreadStatic] private static HashSet<(int Series, int Point)>? _renderPassHiddenLabels;

    // The caller's diagnostic sink for this render pass, for approximations the renderer itself has to make.
    [ThreadStatic] private static ICollection<OfficeDiagnostic>? _renderPassDiagnostics;
    [ThreadStatic] private static CultureInfo? _renderPassCulture;

    /// <summary>Formats the values drawn as text. Parsing cached categories and generated names stays invariant.</summary>
    private static CultureInfo LabelCulture => _renderPassCulture ?? CultureInfo.InvariantCulture;

    private static void ReportRenderApproximation(string source, string approximation) =>
        _renderPassDiagnostics?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
            OfficeDiagnosticCodes.ChartApproximation, approximation, source, OfficeConversionLossKind.Approximation));

    private readonly struct ChartLabelBounds {
        internal ChartLabelBounds(double left, double top, double right, double bottom) {
            Left = left; Top = top; Right = right; Bottom = bottom;
        }

        internal double Left { get; }
        internal double Top { get; }
        internal double Right { get; }
        internal double Bottom { get; }

        internal bool Intersects(ChartLabelBounds other) =>
            Left < other.Right && other.Left < Right && Top < other.Bottom && other.Top < Bottom;
    }

    // Data labels of neighbouring columns or points often land on the same spot. Keep the
    // preferred position when it is free; otherwise move the label by whole label heights,
    // first away from the mark (up), then below, and keep the original position only when
    // no free slot exists inside the chart.
    private const int MaximumPlacedDataLabels = 5_000;

    private static double AvoidDataLabelCollision(OfficeDrawing drawing, double x, double y, double width, double height,
        double? minimumY = null, double? maximumY = null, bool alwaysPlace = false) {
        List<ChartLabelBounds> placed = _renderPassLabels ?? PlacedDataLabels.GetValue(drawing, _ => new List<ChartLabelBounds>());
        // Every label is compared with all earlier ones. This many leave no free space, so the rest keep their place.
        if (!alwaysPlace && placed.Count >= MaximumPlacedDataLabels) return y;
        double step = height + 1D;
        double top = minimumY ?? 0D;
        double bottom = maximumY ?? drawing.Height;
        double[] offsets = { 0D, -step, step, -2D * step, 2D * step, 3D * step, 4D * step };
        foreach (double offset in offsets) {
            double candidate = y + offset;
            if (candidate < top || candidate + height > bottom) continue;
            var bounds = new ChartLabelBounds(x, candidate, x + width, candidate + height);
            if (placed.Any(existing => existing.Intersects(bounds))) continue;
            placed.Add(bounds);
            return candidate;
        }

        placed.Add(new ChartLabelBounds(x, y, x + width, y + height));
        return y;
    }

    private static double MeasureDataLabelText(string label, OfficeChartLayout layout) {
        var font = new OfficeFontInfo(
            string.IsNullOrWhiteSpace(layout.DataLabelFontFamily) ? OfficeFontInfo.Default.FamilyName : layout.DataLabelFontFamily!,
            layout.DataLabelFontSize.ToPoints(), layout.DataLabelFontStyle ?? OfficeFontStyle.Regular);
        OfficeTextMeasurer measurer = OfficeTextMeasurer.Create(font);
        return measurer.MeasureWidth(label, measurer.CreateStyle(font)) * OfficeTextMeasurer.PointsPerInch / OfficeTextMeasurer.DefaultDpi;
    }

    private static void AddDataLabelBox(OfficeDrawing drawing, OfficeChartStyle style, double x, double y, double width, double height) {
        if (!HasVisibleDataLabelBox(style)) {
            return;
        }

        double strokeWidth = style.DataLabelBorderColor.HasValue ? style.DataLabelBorderWidth?.ToPoints() ?? 0.75D : 0D;
        AddShape(
            drawing,
            OfficeShape.Rectangle(width, height),
            x,
            y,
            style.DataLabelFillColor,
            style.DataLabelBorderColor,
            strokeWidth,
            style.DataLabelBorderDashStyle ?? OfficeStrokeDashStyle.Solid);
    }

    private static double FitDataLabelX(OfficeDrawing drawing, double x, double width) {
        double maxX = Math.Max(0D, drawing.Width - width);
        if (x < 0D) {
            return 0D;
        }

        if (x > maxX) {
            return maxX;
        }

        return x;
    }

    private static double FitDataLabelY(OfficeDrawing drawing, double y, double height) {
        double maxY = Math.Max(0D, drawing.Height - height);
        if (y < 0D) {
            return 0D;
        }

        if (y > maxY) {
            return maxY;
        }

        return y;
    }

    private static int EnsureLabelStride(int stride, double unitStep, double minimumStep) {
        int safeStride = Math.Max(1, stride);
        while (unitStep * safeStride < minimumStep) {
            safeStride++;
        }

        return safeStride;
    }

    private static OfficeColor GetLegendTextColor(OfficeChartStyle style) =>
        style.LegendTextColor ?? style.TextColor;

    private static OfficeColor GetDataLabelTextColor(OfficeChartStyle style, OfficeColor fallback) =>
        style.DataLabelTextColor ?? fallback;

    private static void AddChartText(OfficeDrawing drawing, string text, double x, double y, double width, double height, double fontSize, OfficeColor color, OfficeAlignment alignment, OfficeChartStyle style, string? fontFamily = null, OfficeFontStyle? fontStyle = null) {
        if (string.IsNullOrWhiteSpace(text)) {
            return;
        }

        // A box that is cut at the right edge moves back as far as its text needs.
        double needed = Math.Min(width, MeasureChartTextWidth(text, fontFamily ?? style.FontFamily, fontSize, fontStyle ?? OfficeFontStyle.Regular) + 2D);
        if (x + needed > drawing.Width) x = drawing.Width - needed;
        double safeX = Math.Min(Math.Max(0D, x), Math.Max(0D, drawing.Width - 1D));
        double safeY = Math.Min(Math.Max(0D, y), Math.Max(0D, drawing.Height - 1D));
        double safeWidth = Math.Max(0.01D, Math.Min(width, drawing.Width - safeX));
        double safeHeight = Math.Max(0.01D, Math.Min(height, drawing.Height - safeY));

        AddLabelText(
            drawing,
            text,
            safeX,
            safeY,
            safeWidth,
            safeHeight,
            new OfficeFontInfo(string.IsNullOrWhiteSpace(fontFamily) ? style.FontFamily : fontFamily!, fontSize, fontStyle ?? OfficeFontStyle.Regular),
            color,
            alignment,
            Math.Max(fontSize + 1D, safeHeight));
    }

    // Boxes are sized before the fonts of the output are known, and the drawn font can be a little wider than the measured one.
    // Text that fits by that measure is drawn whole; only text without the room for it is shortened.
    private static void AddLabelText(OfficeDrawing drawing, string text, double x, double y, double width, double height, OfficeFontInfo font,
        OfficeColor color, OfficeAlignment alignment, double lineHeight, double rotationDegrees = 0D, double? rotationCenterX = null, double? rotationCenterY = null) {
        if (MeasureChartTextWidth(text, font.FamilyName, font.Size, font.Style) <= width + 0.01D)
            drawing.AddWholeText(text, x, y, width, height, font, color, alignment, lineHeight, rotationDegrees, rotationCenterX, rotationCenterY);
        else
            drawing.AddText(text, x, y, width, height, font, color, alignment, lineHeight, rotationDegrees: rotationDegrees,
                rotationCenterX: rotationCenterX, rotationCenterY: rotationCenterY);
    }
}
