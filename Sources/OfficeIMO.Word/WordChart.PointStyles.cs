using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

public partial class WordChart {
    /// <summary>Replaces a point's fill/outline overrides. Null restores series/theme inheritance.</summary>
    /// <param name="seriesIndex">Zero-based series index in plot order.</param>
    /// <param name="pointIndex">Zero-based point index in the series.</param>
    /// <param name="style">The point style, or null to clear the point's overrides.</param>
    /// <returns>The current chart.</returns>
    public WordChart SetDataPointStyle(int seriesIndex, int pointIndex, OfficeChartPointStyle? style) {
        ArgumentOutOfRangeException.ThrowIfNegative(pointIndex);
        OfficeOpenXmlChartPointStyles.ApplyPoint(SeriesAt(seriesIndex), (uint)pointIndex, style);
        SaveChartSpace();
        return this;
    }
}
