namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Office sizes a legend by its text: these are shares of the font size, measured in its output.
    private const double SeriesKeySize = 0.549D;
    private const double LineKeyWidth = 1.92D;
    private const double LegendLineHeight = 1.21D;
    private const double LegendEntryGap = 0.9D;

    private static OfficeChartLayout WithOfficeLegendSpacing(OfficeChartLayout layout, OfficeChartStyle style, double chartHeight) {
        if (layout.PlotDetails is not { OfficeAxisSteps: true } details) return layout;
        double fontSize = layout.LegendFontSize.ToPoints();
        double rowHeight = LegendLineHeight * fontSize + 6D;
        return layout with {
            // A legend above or below the plot takes the rows it needs, up to two fifths of the chart.
            PlotDetails = details with { MaximumLegendRows = Math.Max(2, (int)Math.Floor(0.4D * chartHeight / rowHeight)) },
            LegendFontFamily = string.IsNullOrWhiteSpace(layout.LegendFontFamily) ? style.FontFamily : layout.LegendFontFamily,
            LegendRowHeight = OfficeLength.Points(rowHeight),
            LegendSwatchSize = OfficeLength.Points(SeriesKeySize * fontSize),
            LegendTextGap = OfficeLength.Points(2.5D)
        };
    }

    // In Office the first series of horizontal bars lies nearest the start of the category axis.
    private static int GetHorizontalBarSeriesSlot(int slot, int count, OfficeChartLayout layout) =>
        layout.ReverseCategoryAxis && IsOfficeChart(layout) ? slot : count - 1 - slot;

    // Office also reverses the columns of each category.
    private static int GetColumnSeriesSlot(int slot, int count, OfficeChartLayout layout) =>
        layout.ReverseCategoryAxis && IsOfficeChart(layout) ? count - 1 - slot : slot;

    // The entries of a chart read from an Office file. Each chart group lists its series on its own: clustered bars from the
    // last to the first, as they are drawn from top to bottom, and stacks from the top down where the legend stands beside them.
    private static IReadOnlyList<OfficeSeries> GetOfficeLegendEntries(OfficeChartSnapshot snapshot, OfficeChartStyle style,
        IReadOnlyList<OfficeSeries> series) {
        OfficeChartLayout layout = snapshot.Layout;
        bool beside = layout.LegendPosition is OfficeChartLegendPosition.Left or OfficeChartLegendPosition.Right or OfficeChartLegendPosition.TopRight;
        return series.Select((item, index) => (Item: item, Index: index, Kind: GetEffectiveSeriesKind(snapshot, item)))
            .GroupBy(entry => (entry.Kind, entry.Item.AxisGroup, entry.Item.LineDetails?.LineGroup))
            .SelectMany(group => ListsLastSeriesFirst(group.Key.Kind) ? group.Reverse() : group)
            .Select(entry => entry.Item with {
                Color = GetSeriesColor(style, series, entry.Index),
                // A filled radar and the ribbons of a 3-D line chart have the square key of an area.
                ChartType = IsRadarChart(entry.Kind) && layout.FillRadarSeries || IsRibbon(entry.Kind) ? OfficeChartType.Area : entry.Kind,
                // The key of a ribbon is painted like the ribbon, not like the line of a flat chart.
                SeriesStyle = IsRibbon(entry.Kind) ? entry.Item.LineDetails?.Ribbon : entry.Item.SeriesStyle
            }).ToList();

        bool IsRibbon(OfficeChartType kind) => IsLineChart(kind) && layout.PlotDetails?.ThreeD != null;

        bool ListsLastSeriesFirst(OfficeChartType kind) => kind switch {
            OfficeChartType.BarClustered => !layout.ReverseCategoryAxis,
            OfficeChartType.ColumnStacked or OfficeChartType.ColumnStacked100 or OfficeChartType.LineStacked or OfficeChartType.LineStacked100 or
                OfficeChartType.AreaStacked or OfficeChartType.AreaStacked100 => beside,
            _ => false
        };
    }

    private static bool HasLineKey(OfficeChartType kind) =>
        IsLineChart(kind) || IsRadarChart(kind) || IsScatterChart(kind) && kind != OfficeChartType.Bubble;

    // One line series widens the keys of all others.
    private static bool HasLineKeys(OfficeChartLayout layout, IReadOnlyList<OfficeSeries> entries) =>
        layout.PlotDetails?.OfficeAxisSteps == true && entries.Any(entry => entry.ShowInLegend && entry.ChartType is OfficeChartType kind && HasLineKey(kind));

    private static double GetLegendKeyWidth(OfficeChartLayout layout, IReadOnlyList<OfficeSeries> entries) =>
        HasLineKeys(layout, entries) ? LineKeyWidth * layout.LegendFontSize.ToPoints() : layout.LegendSwatchSize.ToPoints();

    private static bool IsOfficeChart(OfficeChartLayout layout) => layout.PlotDetails?.OfficeAxisSteps == true;

    // Office shows the legend of a small chart as well, so only other charts leave it out below a width.
    private static bool IsTooNarrowForLegend(OfficeChartLayout layout, double width, double minimum) => !IsOfficeChart(layout) && width < minimum;

    // Whether an entry has room for its key and at least one letter; a legend of an Office chart is not dropped silently.
    private static bool FitsLegendEntry(OfficeChartLayout layout, double width, double textOffset, double minimum) {
        if (!IsOfficeChart(layout)) return width >= minimum;
        if (width >= textOffset + 0.5D * layout.LegendFontSize.ToPoints()) return true;
        ReportRenderApproximation("Legend", "The legend is left out because the chart is too narrow for it.");
        return false;
    }

    private static void ReportHiddenLegendEntries(OfficeChartLayout layout, int count, double visible) {
        if (IsOfficeChart(layout) && visible < count)
            ReportRenderApproximation("Legend", "Legend entries that do not fit the chart are left out.");
    }

    // Letters stand a little above the middle of their row.
    private static double GetLegendKeyCenter(double rowTop, double rowHeight, OfficeChartLayout layout) =>
        rowTop + rowHeight / 2D - 0.15D * layout.LegendFontSize.ToPoints();

    // Office breaks a chart title at the last word that fits; a longer word stays whole.
    private static string[] WrapChartTitle(string title, string fontFamily, double fontSize, OfficeFontStyle fontStyle, double width) {
        if (title.IndexOf('\n') >= 0)
            return title.Split('\n').SelectMany(line => WrapChartTitle(line.TrimEnd('\r'), fontFamily, fontSize, fontStyle, width)).ToArray();
        if (MeasureChartTextWidth(title, fontFamily, fontSize, fontStyle) <= width) return new[] { title };
        var lines = new List<string>();
        string line = string.Empty;
        foreach (string word in title.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            string longer = line.Length == 0 ? word : line + " " + word;
            if (line.Length > 0 && MeasureChartTextWidth(longer, fontFamily, fontSize, fontStyle) > width) {
                lines.Add(line);
                line = word;
            } else {
                line = longer;
            }
        }
        lines.Add(line);
        return lines.ToArray();
    }

    // Whether the automatic crossing with a value axis falls on the end of a plot whose axis is not reversed.
    private static bool CrossesAutomaticallyAtMaximum(OfficeChartLayout layout, double crossing, bool horizontal) =>
        layout.PlotDetails?.OfficeAxisSteps == true && crossing >= 1D && (horizontal
            ? layout.HorizontalAxisCrossingPosition == OfficeChartAxisCrossingPosition.AutoZero && !layout.HorizontalAxisCrossesAt.HasValue && !layout.ReverseVerticalValueAxis
            : layout.VerticalAxisCrossingPosition == OfficeChartAxisCrossingPosition.AutoZero && !layout.VerticalAxisCrossesAt.HasValue && !layout.ReverseHorizontalValueAxis);
}
