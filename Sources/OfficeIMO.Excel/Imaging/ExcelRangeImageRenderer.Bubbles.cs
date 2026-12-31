using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

internal static partial class ExcelRangeImageRenderer {
    // One Excel-to-Core mapping for both PDF and image adapters.
    internal static OfficeSeries CreateBubbleChartSeries(ExcelChartSeries series, bool callerPalette = false) =>
        (OfficeSeries.CreateStoredBubble(series.Name, series.XValues!, series.Values, series.BubbleSizes!,
            callerPalette && series.HasAutomaticColor ? null : ResolveArgb(series.SeriesColorArgb),
            ResolvePointColors(series.PointColorArgb),
            markerOutlineColor: ResolveArgb(series.MarkerOutlineColorArgb),
            markerOutlineWidth: series.MarkerOutlineWidth ?? series.SeriesLineWidth,
            // Excel draws no outline unless one is stored.
            showMarkerOutline: series.MarkerOutlineColorArgb != null || (series.MarkerOutlineWidth ?? series.SeriesLineWidth) != null) with { SeriesStyle = series.SeriesStyle }) with { PointStyles = series.PointStyles };
}
