namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Row padding beside the text and the space between axis labels and a table with its own category row.
    private const double DataTableCategoryPadding = 3.12D;
    private const double DataTableRowPadding = 3.37D;
    private const double DataTableGap = 7.9D;

    private sealed class DataTableGeometry {
        internal DataTableGeometry(OfficeChartLayout layout, IReadOnlyList<LevelRow> heading, IReadOnlyList<OfficeSeries> series, double rowHeight,
            double nameLeft, double nameWidth) {
            Layout = layout; Heading = heading; Series = series; RowHeight = rowHeight; NameLeft = nameLeft; NameWidth = nameWidth;
        }
        internal OfficeChartLayout Layout { get; }
        internal IReadOnlyList<LevelRow> Heading { get; }
        internal IReadOnlyList<OfficeSeries> Series { get; }
        internal double RowHeight { get; }
        internal double NameLeft { get; }
        internal double NameWidth { get; }
        internal double Height => Heading.Sum(row => row.Height) + Series.Count * RowHeight;
    }

    // Below columns, lines and areas the table names the categories; bars and dates keep their axis labels.
    private static bool ReplacesCategoryLabels(OfficeChartSnapshot snapshot, OfficeChartLayout layout) =>
        layout.PlotDetails is { DataTable: not null, DateSlots: null } && !IsBarChart(snapshot.ChartType) && !IsScatterChart(snapshot.ChartType);

    private static DataTableGeometry CreateDataTable(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double plotWidth) {
        OfficeChartDataTable table = layout.PlotDetails!.DataTable!;
        OfficeChartLayout text = layout with {
            AxisLabelFontSize = table.FontSize is double size ? OfficeLength.Points(size) : layout.AxisLabelFontSize,
            AxisTextFontFamily = table.FontFamily ?? layout.AxisTextFontFamily,
            AxisTextFontStyle = table.FontStyle ?? layout.AxisTextFontStyle,
            AxisNumberFormat = null
        };
        double fontSize = text.AxisLabelFontSize.ToPoints(), lineHeight = GetLabelLineHeight(text);
        IReadOnlyList<LevelRow> heading = GetLevelRows(snapshot, text, layout.PlotDetails.CategoryLevels, plotWidth, DataTableCategoryPadding, breakWords: true);
        // Stacked columns and side-by-side bars list their series from the top of the chart down.
        OfficeChartType kind = snapshot.ChartType;
        bool stacked = IsStackedBarOrColumnChart(kind) || IsPercentStackedBarOrColumnChart(kind);
        OfficeSeries[] series = snapshot.Data.Series.ToArray();
        if (stacked != IsBarChart(kind)) Array.Reverse(series);
        bool lineKeys = HasLineKeys(snapshot);
        double nameLeft = (table.ShowKeys ? lineKeys ? 2.44D : 1.136D : 0.187D) * fontSize;
        double names = series.Select(item => MeasureAxisLabelWidth(item.Name, text)).DefaultIfEmpty(0D).Max();
        return new DataTableGeometry(text, heading, series, lineHeight + DataTableRowPadding, nameLeft, nameLeft + names + 0.245D * fontSize);
    }

    private static bool HasLineKeys(OfficeChartSnapshot snapshot) =>
        snapshot.Data.Series.Any(series => IsLineChart(GetEffectiveSeriesKind(snapshot, series)));

    private static double GetDataTableNameWidth(OfficeChartSnapshot snapshot, OfficeChartLayout layout) =>
        layout.PlotDetails?.DataTable == null || IsScatterChart(snapshot.ChartType) ? 0D : CreateDataTable(snapshot, layout, 1000D).NameWidth;

    private static void AddDataTable(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartData stored, double plotLeft, double plotWidth, double top,
        OfficeChartStyle style, OfficeChartLayout layout) {
        OfficeChartDataTable table = layout.PlotDetails!.DataTable!;
        DataTableGeometry geometry = CreateDataTable(snapshot, layout, plotWidth);
        OfficeChartLayout text = geometry.Layout;
        OfficeColor color = table.TextColor ?? style.MutedTextColor;
        double fontSize = text.AxisLabelFontSize.ToPoints(), lineHeight = GetLabelLineHeight(text), boxOffset = (GetAxisLabelBoxHeight(text) - lineHeight) / 2D;
        int count = Math.Max(1, snapshot.Data.Categories.Count);
        double slot = plotWidth / count, left = plotLeft - geometry.NameWidth, right = plotLeft + plotWidth;
        // A table below dates lists the points in source order whatever their place on the axis.
        bool reversed = layout.ReverseCategoryAxis && ReplacesCategoryLabels(snapshot, layout);
        double At(int boundary) => reversed ? right - boundary * slot : plotLeft + boundary * slot;

        double rowTop = top;
        for (int level = 0; level < geometry.Heading.Count; level++) {
            LevelRow row = geometry.Heading[level];
            foreach ((int start, int end, IReadOnlyList<string> lines) in row.Cells)
                AddLabelLines(drawing, lines, Math.Min(At(start), At(end)), rowTop + (row.Height - lines.Count * lineHeight) / 2D - boxOffset,
                    slot * (end - start), color, style, text);
            foreach ((int start, _, _) in row.Cells)
                if (start > 0 && table.ShowVerticalBorders) VerticalLine(At(start), rowTop, row.Height);
            rowTop += row.Height;
            if (level + 1 < geometry.Heading.Count && table.ShowHorizontalBorders) HorizontalLine(plotLeft, rowTop);
        }
        double seriesTop = rowTop, bottom = top + geometry.Height;
        bool lineKeys = HasLineKeys(snapshot);
        OfficeChartType kind = snapshot.ChartType;
        bool reverseSeries = (IsStackedBarOrColumnChart(kind) || IsPercentStackedBarOrColumnChart(kind)) != IsBarChart(kind);
        for (int index = 0; index < geometry.Series.Count; index++, rowTop += geometry.RowHeight) {
            OfficeSeries series = geometry.Series[index];
            int sourceIndex = reverseSeries ? geometry.Series.Count - 1 - index : index;
            double textTop = rowTop + (geometry.RowHeight - lineHeight) / 2D - boxOffset;
            if (table.ShowKeys) AddSeriesKey(drawing, GetEffectiveSeriesKind(snapshot, series), series, GetSeriesColor(style, snapshot.Data.Series, sourceIndex),
                left + (lineKeys ? 0.315D : 0.35D) * fontSize, rowTop + geometry.RowHeight / 2D, fontSize, lineKeys);
            AddLabelLines(drawing, new[] { series.Name }, left + geometry.NameLeft, textTop, geometry.NameWidth - geometry.NameLeft, color, style, text, OfficeAlignment.Left);
            for (int category = 0; category < count; category++) {
                // The table shows stored values, also those a logarithmic axis cannot plot. An empty cell stays empty unless the plot shows it at zero.
                if (sourceIndex >= stored.Series.Count || !TryGetSeriesValue(stored.Series[sourceIndex], category, out double value)) {
                    if (layout.BlankDisplay != OfficeChartBlankDisplay.Zero || !TryGetSeriesValue(series, category, out value)) continue;
                    value = GetSourceSeriesValue(series, category, value);
                }
                string label = FormatAxisValue(value, text, percentDefault: false, series.LineDetails?.ValueFormats?[category] ?? "General");
                AddLabelLines(drawing, new[] { label }, Math.Min(At(category), At(category + 1)), textTop, slot, color, style, text);
            }
            if (index > 0 && table.ShowHorizontalBorders) HorizontalLine(left, rowTop);
        }
        if (table.ShowHorizontalBorders) HorizontalLine(table.ShowOutline ? left : plotLeft, seriesTop);
        if (table.ShowVerticalBorders) {
            VerticalLine(plotLeft, seriesTop, bottom - seriesTop);
            for (int category = 1; category < count; category++) VerticalLine(At(category), seriesTop, bottom - seriesTop);
        }
        if (table.ShowOutline) {
            HorizontalLine(plotLeft, top);
            HorizontalLine(left, bottom);
            if (!table.ShowHorizontalBorders) HorizontalLine(left, seriesTop, plotLeft - left);
            VerticalLine(plotLeft, top, seriesTop - top);
            VerticalLine(left, seriesTop, bottom - seriesTop);
            VerticalLine(right, top, bottom - top);
        }

        void HorizontalLine(double x, double y, double? length = null) =>
            AddTableLine(OfficeShape.Line(0D, 0D, length ?? right - x, 0D), x, y);
        void VerticalLine(double x, double y, double length) => AddTableLine(OfficeShape.Line(0D, 0D, 0D, length), x, y);
        void AddTableLine(OfficeShape line, double x, double y) {
            if (table.BorderColor is OfficeColor border && table.BorderWidth > 0D) AddShape(drawing, line, x, y, null, border, table.BorderWidth);
        }
    }

    // A square for filled series, or a piece of the line with its marker. One line series widens the keys of all others.
    private static void AddSeriesKey(OfficeDrawing drawing, OfficeChartType kind, OfficeSeries series, OfficeColor color, double x, double centerY,
        double fontSize, bool lineKeys) {
        double height = SeriesKeySize * fontSize, width = lineKeys ? LineKeyWidth * fontSize : height;
        if (kind == OfficeChartType.Bubble) {
            AddBubbleKey(drawing, x + (width - height) / 2D, centerY, height, color, series.SeriesStyle);
            return;
        }
        if (!HasLineKey(kind)) {
            AddStyledPointPolygon(drawing, new[] { new OfficePoint(x, centerY - height / 2D), new OfficePoint(x + width, centerY - height / 2D),
                new OfficePoint(x + width, centerY + height / 2D), new OfficePoint(x, centerY + height / 2D) }, color, series.SeriesStyle?.WithoutShadow(), null, 0D);
            return;
        }
        if (series.ConnectLine && series.SeriesStyle?.ShowOutline != false)
            AddShape(drawing, OfficeShape.Line(0D, 0D, width, 0D), x, centerY, null, series.SeriesStyle?.OutlineColor ?? color,
                GetSeriesStrokeWidth(series, 1.8D), GetSeriesStrokeDashStyle(series));
        if (series.ShowMarkers && series.MarkerShape != OfficeChartMarkerShape.None)
            AddMarker(drawing, (series with { MarkerSize = OfficeLength.Points(0.6D * fontSize) }).WithLineDetails(series.LineDetails?.WithoutMarkerShadow()), new OfficePoint(x + width / 2D, centerY), 4D,
                GetUniformPointColor(series) ?? color, 1D, key: true);
    }

    // The fill of a series' own markers is stored as one colour for all of its points.
    private static OfficeColor? GetUniformPointColor(OfficeSeries series) =>
        series.PointColors is { Count: > 0 } colors && colors.All(item => item == colors[0]) ? colors[0] : null;
}
