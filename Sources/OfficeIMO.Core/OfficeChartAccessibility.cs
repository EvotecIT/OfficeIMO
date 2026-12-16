using System.Globalization;
using System.Text;

namespace OfficeIMO;

/// <summary>Alternative text that native chart writers derive from <see cref="OfficeChartOptions"/>.</summary>
internal static class OfficeChartAccessibility {
    /// <summary>
    /// The chart's alternative text: <see cref="OfficeChartOptions.AltText"/>, followed by a data summary when
    /// <see cref="OfficeChartOptions.IncludeDataSummary"/> is set and the data is known. Null when there is none or the
    /// chart is decorative.
    /// </summary>
    internal static string? ResolveAltText(OfficeChartOptions? options, OfficeChartType type, OfficeChartData? data) {
        if (options == null || options.Decorative) return null;
        string? text = string.IsNullOrWhiteSpace(options.AltText) ? null : options.AltText!.Trim();
        if (!options.IncludeDataSummary || data == null) return text;
        string summary = "Data summary:" + Environment.NewLine + CreateDataSummary(type, data).Trim();
        return text == null ? summary : text + Environment.NewLine + Environment.NewLine + summary;
    }

    /// <summary>A deterministic plain-text table of the chart data, for alternative text and accessibility review.</summary>
    internal static string CreateDataSummary(OfficeChartType chartKind, OfficeChartData data) {
        ArgumentNullException.ThrowIfNull(data);
        var builder = new StringBuilder();
        builder.Append("Chart kind: ").Append(chartKind).AppendLine();
        if ((chartKind == OfficeChartType.Scatter || chartKind == OfficeChartType.Bubble) &&
            data.Series.Any(series => series.XValues != null)) {
            AppendNumericPointDataSummary(builder, data, includeBubbleSize: chartKind == OfficeChartType.Bubble);
            return builder.ToString();
        }
        builder.Append("Category");
        foreach (OfficeSeries series in data.Series) {
            builder.Append('\t').Append(CleanSummaryValue(series.Name));
        }
        builder.AppendLine();
        for (int categoryIndex = 0; categoryIndex < data.Categories.Count; categoryIndex++) {
            builder.Append(CleanSummaryValue(data.Categories[categoryIndex]));
            foreach (OfficeSeries series in data.Series) {
                builder.Append('\t');
                if (categoryIndex < series.Values.Count) {
                    builder.Append(series.Values[categoryIndex].ToString("G", CultureInfo.InvariantCulture));
                }
            }
            if (categoryIndex + 1 < data.Categories.Count) builder.AppendLine();
        }
        return builder.ToString();
    }

    private static void AppendNumericPointDataSummary(StringBuilder builder, OfficeChartData data,
        bool includeBubbleSize) {
        builder.AppendLine(includeBubbleSize ? "Series\tX\tY\tSize" : "Series\tX\tY");
        bool firstPoint = true;
        foreach (OfficeSeries series in data.Series) {
            for (int pointIndex = 0; pointIndex < series.Values.Count; pointIndex++) {
                if (!firstPoint) builder.AppendLine();
                firstPoint = false;
                builder.Append(CleanSummaryValue(series.Name)).Append('\t');
                if (series.XValues != null && pointIndex < series.XValues.Count) {
                    builder.Append(series.XValues[pointIndex].ToString("G", CultureInfo.InvariantCulture));
                } else if (pointIndex < data.Categories.Count) {
                    builder.Append(CleanSummaryValue(data.Categories[pointIndex]));
                }
                builder.Append('\t')
                    .Append(series.Values[pointIndex].ToString("G", CultureInfo.InvariantCulture));
                if (includeBubbleSize) {
                    builder.Append('\t');
                    if (series.BubbleSizes != null && pointIndex < series.BubbleSizes.Count) {
                        builder.Append(series.BubbleSizes[pointIndex]
                            .ToString("G", CultureInfo.InvariantCulture));
                    }
                }
            }
        }
    }

    private static string CleanSummaryValue(string? value) =>
        (value ?? string.Empty).Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
}
