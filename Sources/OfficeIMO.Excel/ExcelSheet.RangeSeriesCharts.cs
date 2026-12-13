namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    // For category charts X is the categories and Y the values: every series must use the same category range and a values
    // range with the same number of cells. Ranges without a sheet name refer to this worksheet.
    private ExcelChart AddSeriesRangesChart(OfficeChartType type, IReadOnlyList<ExcelChartSeriesRange> ranges, OfficeChartOptions? options) {
        var native = options as ExcelChartOptions;
        int row = native?.Row ?? 1;
        int column = native?.Column ?? 1;
        OfficeLength width = options?.Width ?? OfficeLength.Pixels(640);
        OfficeLength height = options?.Height ?? OfficeLength.Pixels(360);
        if (type == OfficeChartType.Scatter || type == OfficeChartType.Bubble) {
            return PlaceChart(() => AddChartFromSeriesRanges(ranges, row, column, width, height, type, options?.Title), options);
        }

        ValidateChartPlacement(row, column, width, height);
        // Like the chart-data sheet path, only a drawing is added, so bulk-written rows keep their direct save model.
        using var preserveFastSaveState = _excelDocument.PreserveDirectDataSetFastSaveStateDuringDirtyMarks();
        ExcelChartRangeSeries rangeSeries = ExcelChartRangeSeries.Resolve(this, ranges);
        ExcelChartData? data = ReadCachedData(native, type);
        if (data != null) {
            rangeSeries.ValidateCache(data);
        } else if (native?.IncludeCachedData ?? true) {
            data = rangeSeries.ReadCache();
        }

        // The range descriptor only shapes the series; ApplyFormulas then points each series at its own ranges.
        var shape = new ExcelChartDataRange(Name, 1, 1, rangeSeries.PointCount, ranges.Count, hasHeaderRow: false);
        return PlaceChart(() => AddChartInternal(shape, row, column, width, height, type, data, options?.Title, preserveDeferredDataSetCandidate: true,
            nativeSeriesNames: rangeSeries.ResolveNames(data), rangeSeries: rangeSeries), options);
    }
}
