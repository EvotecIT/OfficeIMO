using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

internal static partial class ExcelRangeImageRenderer {
    // One Excel-to-Core mapping for both PDF and image adapters. Zero-size entries retain
    // X/Y alignment and axis bounds without painting negatives; chart data read back keeps them.
    internal static OfficeSeries CreateBubbleChartSeries(ExcelChartSeries series, bool callerPalette = false, bool keepNegativeSizes = false) =>
        (OfficeSeries.CreateBubble(series.Name, series.XValues!, series.Values,
            keepNegativeSizes ? series.BubbleSizes! : series.BubbleSizes!.Select(size => Math.Max(0D, size)),
            callerPalette && series.HasAutomaticColor ? null : ResolveArgb(series.SeriesColorArgb),
            ResolvePointColors(series.PointColorArgb),
            markerOutlineColor: ResolveArgb(series.MarkerOutlineColorArgb),
            markerOutlineWidth: series.MarkerOutlineWidth ?? series.SeriesLineWidth) with { SeriesStyle = series.SeriesStyle }) with { PointStyles = series.PointStyles };
}
