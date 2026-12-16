using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Markup;

/// <summary>
/// Resolves markup chart tokens to the shared chart contract used by every exporter and emitter.
/// </summary>
internal static class OfficeMarkupChartKindResolver {
    internal static OfficeChartType Resolve(string chartType) => TryResolve(chartType) ?? OfficeChartType.ColumnClustered;

    internal static OfficeChartType? TryResolve(string chartType) {
        string normalized = new string((chartType ?? string.Empty)
            .Where(char.IsLetterOrDigit).Select(char.ToLowerInvariant).ToArray());
        return normalized switch {
            "column" or "clusteredcolumn" or "columnclustered" => OfficeChartType.ColumnClustered,
            "line" => OfficeChartType.Line,
            "bar" or "clusteredbar" or "barclustered" => OfficeChartType.BarClustered,
            "stackedbar" or "barstacked" => OfficeChartType.BarStacked,
            "stackedcolumn" or "columnstacked" => OfficeChartType.ColumnStacked,
            "pie" => OfficeChartType.Pie,
            "doughnut" or "donut" => OfficeChartType.Doughnut,
            "scatter" or "xy" => OfficeChartType.Scatter,
            "area" => OfficeChartType.Area,
            _ => null
        };
    }

    /// <summary>Resolves a chart whose data is written inline. Text categories have no position on a scatter chart's X axis, so they are drawn as columns.</summary>
    internal static OfficeChartType Resolve(string chartType, IEnumerable<string> categories) {
        OfficeChartType type = Resolve(chartType);
        return type == OfficeChartType.Scatter && !categories.All(category =>
            double.TryParse(category, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && !double.IsNaN(value) && !double.IsInfinity(value))
            ? OfficeChartType.ColumnClustered : type;
    }
}
