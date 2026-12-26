namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Office sizes a legend by its text: these are shares of the font size, measured in its output.
    private const double SeriesKeySize = 0.549D;
    private const double LineKeyWidth = 1.92D;
    private const double LegendLineHeight = 1.21D;

    private static OfficeChartLayout WithOfficeLegendSpacing(OfficeChartLayout layout, OfficeChartStyle style) {
        if (layout.PlotDetails?.OfficeAxisSteps != true) return layout;
        double fontSize = layout.LegendFontSize.ToPoints();
        return layout with {
            LegendFontFamily = string.IsNullOrWhiteSpace(layout.LegendFontFamily) ? style.FontFamily : layout.LegendFontFamily,
            LegendRowHeight = OfficeLength.Points(LegendLineHeight * fontSize + 6D),
            LegendSwatchSize = OfficeLength.Points(SeriesKeySize * fontSize),
            LegendTextGap = OfficeLength.Points(2.5D)
        };
    }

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
                // A filled radar has the square key of an area.
                ChartType = IsRadarChart(entry.Kind) && layout.FillRadarSeries ? OfficeChartType.Area : entry.Kind
            }).ToList();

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

    // Letters stand a little above the middle of their row.
    private static double GetLegendKeyCenter(double rowTop, double rowHeight, OfficeChartLayout layout) =>
        rowTop + rowHeight / 2D - 0.15D * layout.LegendFontSize.ToPoints();

    // Office breaks a chart title at the last word that fits; a longer word stays whole.
    private static string[] WrapChartTitle(string title, string fontFamily, double fontSize, OfficeFontStyle fontStyle, double width) {
        if (title.IndexOf('\n') >= 0 || MeasureChartTextWidth(title, fontFamily, fontSize, fontStyle) <= width) return new[] { title };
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
