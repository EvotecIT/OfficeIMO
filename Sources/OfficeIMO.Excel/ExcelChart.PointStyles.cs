using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    internal void ApplySharedPointStyles(System.Collections.Generic.IReadOnlyList<OfficeSeries> series) {
        for (int index = 0; index < series.Count; index++) {
            OfficeSeries data = series[index];
            if (data.PointStyles != null)
                ApplySeriesByIndex(index, (OfficeXmlNode native) => OfficeOpenXmlChartPointStyles.ApplySeries(native, data));
        }
        Save();
    }

    internal void ApplySharedPointExplosions(System.Collections.Generic.IReadOnlyList<OfficeSeries> series) {
        for (int index = 0; index < series.Count; index++) {
            OfficeSeries data = series[index];
            if (data.PointExplosions != null)
                ApplySeriesByIndex(index, (OfficeXmlNode native) => OfficeOpenXmlChartExplosions.ApplySeries(native, data));
        }
        Save();
    }

    internal void ApplySharedTrendlines(System.Collections.Generic.IReadOnlyList<OfficeSeries> series) {
        for (int index = 0; index < series.Count; index++) {
            if (series[index].Trendline is { } trendline)
                ApplySeriesByIndex(index, (OfficeXmlNode native) => OfficeOpenXmlChartTrendlines.Apply(native, trendline, theme: null));
        }
        Save();
    }

    /// <summary>Replaces a point's fill/outline overrides. Null restores series/theme inheritance.</summary>
    /// <param name="seriesIndex">Zero-based series position in plot order.</param>
    /// <param name="pointIndex">Zero-based point index in the series.</param>
    /// <param name="style">The fill and outline, or null to inherit them.</param>
    public ExcelChart SetDataPointStyle(int seriesIndex, int pointIndex, OfficeChartPointStyle? style) {
        ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
        ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
        if (!ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => OfficeOpenXmlChartPointStyles.ApplyPoint(series, (uint)pointIndex, style)))
            throw new ArgumentOutOfRangeException(nameof(seriesIndex));
        Save();
        return this;
    }

    /// <summary>Replaces a point's fill/outline overrides in the first series with this name. Null restores series/theme inheritance.</summary>
    /// <param name="seriesName">The series name.</param>
    /// <param name="pointIndex">Zero-based point index in the series.</param>
    /// <param name="style">The fill and outline, or null to inherit them.</param>
    /// <param name="ignoreCase">Whether the series name match ignores case.</param>
    public ExcelChart SetDataPointStyle(string seriesName, int pointIndex, OfficeChartPointStyle? style, bool ignoreCase = true) {
        int seriesIndex = FindSeriesIndex(seriesName, ignoreCase);
        if (seriesIndex < 0) throw new InvalidOperationException($"Series '{seriesName}' was not found.");
        return SetDataPointStyle(seriesIndex, pointIndex, style);
    }

    /// <summary>Sets one pie or doughnut slice's outward offset as a percentage of its radius. Null restores the series offset; zero explicitly removes the slice offset.</summary>
    /// <param name="seriesIndex">Zero-based series position in plot order.</param>
    /// <param name="pointIndex">Zero-based point index in the series.</param>
    /// <param name="percent">The offset, or null to inherit the series offset.</param>
    public ExcelChart SetDataPointExplosion(int seriesIndex, int pointIndex, int? percent) {
        ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
        ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
        if (!ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => OfficeOpenXmlChartExplosions.ApplyPoint(series, (uint)pointIndex, percent)))
            throw new ArgumentOutOfRangeException(nameof(seriesIndex));
        Save();
        return this;
    }
}
