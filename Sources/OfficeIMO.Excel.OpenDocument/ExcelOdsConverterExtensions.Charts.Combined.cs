using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

// ODF names a kind for every series, but has one stacking setting for the whole plot area. Lines in a chart
// with columns or areas are never stacked, so the setting belongs to the columns and areas there.
public static partial class ExcelOdsConverterExtensions {
    private enum ChartFamily { Column, Bar, Line, Area, Other }

    private static ChartFamily GetChartFamily(OfficeChartType type) => type switch {
        >= OfficeChartType.ColumnClustered and <= OfficeChartType.ColumnStacked100 => ChartFamily.Column,
        >= OfficeChartType.BarClustered and <= OfficeChartType.BarStacked100 => ChartFamily.Bar,
        >= OfficeChartType.Line and <= OfficeChartType.LineStacked100 => ChartFamily.Line,
        >= OfficeChartType.Area and <= OfficeChartType.AreaStacked100 => ChartFamily.Area,
        _ => ChartFamily.Other
    };

    private static bool IsStackedChart(OfficeChartType type) => type is OfficeChartType.ColumnStacked or OfficeChartType.BarStacked
        or OfficeChartType.LineStacked or OfficeChartType.AreaStacked;

    private static bool IsPercentageChart(OfficeChartType type) => type is OfficeChartType.ColumnStacked100 or OfficeChartType.BarStacked100
        or OfficeChartType.LineStacked100 or OfficeChartType.AreaStacked100;

    /// <summary>Finds the kind of the whole chart and of every series, or says why ODF cannot hold them together.</summary>
    private static string? PlanCombinedChart(OfficeChartType chartType, IReadOnlyList<ExcelChartSeries> series,
        out OfficeChartType plotType, out (OfficeChartType? Kind, bool Secondary)[] plan) {
        plotType = chartType;
        plan = new (OfficeChartType? Kind, bool Secondary)[series.Count];
        var types = new OfficeChartType[series.Count];
        for (int index = 0; index < types.Length; index++) types[index] = series[index].ChartType ?? chartType;
        bool hasSecondary = series.Any(static item => item.AxisGroup == OfficeChartAxisGroup.Secondary)
            && series.Any(static item => item.AxisGroup == OfficeChartAxisGroup.Primary);
        if (!hasSecondary && types.Distinct().Count() == 1) {
            plotType = types[0];
            return null;
        }
        ChartFamily[] families = types.Select(GetChartFamily).ToArray();
        if (families.Contains(ChartFamily.Other) || families.Contains(ChartFamily.Bar) && families.Any(static family => family != ChartFamily.Bar))
            return ChartKindsReason;
        bool onlyLines = families.All(static family => family == ChartFamily.Line);
        OfficeChartType? stacking = null;
        foreach (IGrouping<(ChartFamily Family, OfficeChartAxisGroup Axis), int> group in Enumerable.Range(0, types.Length)
            .GroupBy(index => (families[index], series[index].AxisGroup))) {
            OfficeChartType type = types[group.First()];
            bool single = group.Skip(1).Any() == false;
            if (group.Any(index => types[index] != type)) return ChartStackingReason;
            if (group.Key.Family == ChartFamily.Line && !onlyLines) {
                if (type != OfficeChartType.Line && (!single || IsPercentageChart(type))) return ChartStackingReason;
                continue;
            }
            // One series looks the same with and without stacking, except for percentages.
            if (single && !IsPercentageChart(type)) continue;
            if (stacking.HasValue && (IsStackedChart(stacking.Value) != IsStackedChart(type)
                || IsPercentageChart(stacking.Value) != IsPercentageChart(type))) return ChartStackingReason;
            stacking = type;
        }
        // Percentages would also apply to lines and to a second axis with other series.
        if (stacking.HasValue && IsPercentageChart(stacking.Value)
            && types.Any(type => !IsPercentageChart(type))) return ChartStackingReason;
        ChartFamily main = families.Where(static family => family != ChartFamily.Line).DefaultIfEmpty(ChartFamily.Line).First();
        plotType = GetCombinedType(main, stacking.HasValue && IsStackedChart(stacking.Value), stacking.HasValue && IsPercentageChart(stacking.Value));
        for (int index = 0; index < plan.Length; index++)
            plan[index] = (types[index], hasSecondary && series[index].AxisGroup == OfficeChartAxisGroup.Secondary);
        return null;
    }

    private static OfficeChartType GetCombinedType(ChartFamily family, bool stacked, bool percentage) => family switch {
        ChartFamily.Bar => percentage ? OfficeChartType.BarStacked100 : stacked ? OfficeChartType.BarStacked : OfficeChartType.BarClustered,
        ChartFamily.Line => percentage ? OfficeChartType.LineStacked100 : stacked ? OfficeChartType.LineStacked : OfficeChartType.Line,
        ChartFamily.Area => percentage ? OfficeChartType.AreaStacked100 : stacked ? OfficeChartType.AreaStacked : OfficeChartType.Area,
        _ => percentage ? OfficeChartType.ColumnStacked100 : stacked ? OfficeChartType.ColumnStacked : OfficeChartType.ColumnClustered
    };

    /// <summary>Finds the Excel kind and axis of every series of an ODF chart that combines kinds or has a second value axis.</summary>
    private static bool TryPlanExcelCombinedChart(OdsChart chart, out (OfficeChartType Type, OfficeChartAxisGroup Axis)[]? plan) {
        plan = null;
        string expectedClass = chart.ChartClass == "chart:ring" ? "chart:circle" : chart.ChartClass;
        string[] classes = chart.Series.Select(series => series.ChartClass ?? expectedClass).ToArray();
        bool combined = classes.Any(name => name != expectedClass);
        bool hasSecondary = chart.Series.Any(static series => series.IsSecondary) && chart.Series.Any(static series => !series.IsSecondary);
        // Excel has no second axis for three-dimensional charts of one kind.
        if (!combined && (!hasSecondary || chart.IsThreeDimensional)) return true;
        var families = new ChartFamily[classes.Length];
        for (int index = 0; index < families.Length; index++) {
            families[index] = classes[index] switch {
                "chart:bar" => chart.VerticalBars == true ? ChartFamily.Bar : ChartFamily.Column,
                "chart:line" => ChartFamily.Line,
                "chart:area" => ChartFamily.Area,
                _ => ChartFamily.Other
            };
            // Excel shows other kinds on a second axis only when they are combined with columns, lines or areas.
            if (families[index] == ChartFamily.Other) return !combined;
        }
        if (families.Contains(ChartFamily.Bar) && families.Any(static family => family != ChartFamily.Bar)) return false;
        bool onlyLines = families.All(static family => family == ChartFamily.Line);
        plan = new (OfficeChartType, OfficeChartAxisGroup)[families.Length];
        for (int index = 0; index < plan.Length; index++) {
            bool secondary = hasSecondary && chart.Series[index].IsSecondary;
            ChartFamily family = families[index];
            bool plain = family == ChartFamily.Line && !onlyLines || !chart.IsPercentage
                && Enumerable.Range(0, families.Length).Count(other => families[other] == family
                    && (hasSecondary && chart.Series[other].IsSecondary) == secondary) == 1;
            plan[index] = (GetCombinedType(family, !plain && chart.IsStacked, !plain && chart.IsPercentage),
                secondary ? OfficeChartAxisGroup.Secondary : OfficeChartAxisGroup.Primary);
        }
        return true;
    }

    private static string? ToOdfSolidType(string? barShape) => barShape switch {
        "cylinder" => "cylinder",
        "cone" or "coneToMax" => "cone",
        "pyramid" or "pyramidToMax" => "pyramid",
        _ => null
    };

    private const string ChartKindsReason = "Combinations of columns, lines and areas become ODF charts with their second axis. Combinations with horizontal bars, scatter, pie, radar, stock, bubble or three-dimensional series are not translated.";
    private const string ChartStackingReason = "ODF has one stacking setting for a whole chart. Combined charts whose series are stacked in different ways are not translated.";
    private const string ChartTypeReason = "Excel charts of a kind that ODF does not have, such as treemap or pie of pie, and surface charts are not translated.";
    private const string ChartPivotReason = "Charts of a pivot table are not translated.";
    private const string ChartSourceReason = "Charts are translated when their categories, names and numbers stand in converted cells. Charts without names or categories, with categories on several levels, with names or numbers typed into the chart, whose series have different categories or lengths, or with text among the numbers are not translated.";
    private const string ChartAppearanceReason = "Charts with styled line points, pulled-out slices or bars of different shapes are not translated.";
    private const string ChartPlacementReason = "Charts without a cell anchor, inside merged cells or larger than 2000 pixels are not translated.";
    private const string ChartUnreadableReason = "Charts whose drawing, data or settings cannot be read are not translated.";
}
