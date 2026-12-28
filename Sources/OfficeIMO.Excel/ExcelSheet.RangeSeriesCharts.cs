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

    /// <summary>Adds a bubble chart whose numbers are stored on the hidden chart data sheet. A missing number (NaN) is an empty cell.</summary>
    internal ExcelChart AddBubbleChart(IReadOnlyList<(string Name, double[] X, double[] Y, double[] Sizes)> series, ExcelChartOptions options) {
        ExcelSheet dataSheet = _excelDocument.GetOrCreateChartDataSheet();
        int points = series.Max(static item => item.Sizes.Length);
        int headerRow = _excelDocument.ReserveChartDataStartRow(dataSheet, points + 1);
        var cells = new List<(int Row, int Column, object Value)>();
        var ranges = new ExcelChartSeriesRange[series.Count];
        for (int index = 0; index < ranges.Length; index++) {
            (string name, double[] x, double[] y, double[] sizes) = series[index];
            int column = index * 3 + 1;
            cells.Add((headerRow, column + 1, name));
            string Write(int offset, double[] numbers) {
                for (int point = 0; point < numbers.Length; point++)
                    if (!double.IsNaN(numbers[point])) cells.Add((headerRow + 1 + point, column + offset, numbers[point]));
                return ExcelChartUtils.BuildSheetQualifiedRange(dataSheet.Name,
                    ExcelChartUtils.BuildRangeA1(headerRow + 1, column + offset, headerRow + numbers.Length, column + offset));
            }
            ranges[index] = new ExcelChartSeriesRange(name, Write(0, x), Write(1, y), Write(2, sizes)) {
                NameCellA1 = ExcelChartUtils.BuildSheetQualifiedRange(dataSheet.Name, ExcelA1.CellReference(headerRow, column + 1))
            };
        }
        dataSheet.SetValues(cells.OrderBy(static cell => cell.Row).ThenBy(static cell => cell.Column));
        return AddSeriesRangesChart(OfficeChartType.Bubble, ranges, options);
    }
}
