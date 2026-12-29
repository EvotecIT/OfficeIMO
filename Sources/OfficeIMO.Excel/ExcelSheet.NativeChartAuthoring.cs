namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>Adds an editable chart linked to worksheet cells, so it follows later changes to them.</summary>
    /// <remarks>
    /// A string converts to the range: an A1 reference or the name of a native table on this worksheet. Table totals are excluded and
    /// native hidden headers are respected. A descriptor with a sheet, start cell and size can be horizontal or on another sheet.
    /// <see cref="ExcelChartDataRange.From(IEnumerable{ExcelChartSeriesRange})"/> gives every series its own ranges, which need not be adjacent.
    /// Scatter and bubble charts use the X, Y and bubble-size ranges as given and store formulas only; every bubble series needs a
    /// bubble-size range. <see cref="ExcelChartOptions.CachedData"/> supplies an explicit cache for a descriptor or series ranges, and
    /// <see cref="ExcelChartOptions.PivotTableName"/> links the chart to a pivot table as its pivot chart.
    /// </remarks>
    [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026 // The other AddChart overload takes in-memory data, so no call is ambiguous.
    public ExcelChart AddChart(OfficeChartType type, ExcelChartDataRange data, OfficeChartOptions? options = null) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(data);
        if (data.RangeOrTable != null) return AddRangeOrTableChart(type, data.RangeOrTable, options);
        if (data.SeriesRanges != null) return AddSeriesRangesChart(type, data.SeriesRanges, options);
        var native = options as ExcelChartOptions;
        return PlaceChart(() => AddChart(data, native?.Row ?? 1, native?.Column ?? 1,
            options?.Width, options?.Height, type, ReadCachedData(native, type), options?.Title), options);
    }

    private ExcelChartData? ReadCachedData(ExcelChartOptions? options, OfficeChartType type) =>
        options?.CachedData == null ? null : ToExcelChartData(options.CachedData, type, keepChartType: true);

    private ExcelChart AddRangeOrTableChart(OfficeChartType type, string rangeOrTable, OfficeChartOptions? options) {
        var native = options as ExcelChartOptions;
        int row = native?.Row ?? 1;
        int column = native?.Column ?? 1;
        bool includeCache = native?.IncludeCachedData ?? true;
        if (ExcelA1.TryParseRange(rangeOrTable, out _, out _, out _, out _)) {
            return PlaceChart(() => AddChartFromRange(rangeOrTable, row, column, options?.Width, options?.Height,
                type, native?.HasHeaders ?? true, options?.Title, includeCache), options);
        }
        return PlaceChart(() => AddChartFromTable(rangeOrTable, row, column, options?.Width, options?.Height,
            type, options?.Title, includeCache), options);
    }

    // Links the new chart to its pivot table and moves it to a new chart sheet when the options ask for either.
    // The pivot table is resolved first, so an unknown name leaves the worksheet unchanged.
    private ExcelChart PlaceChart(Func<ExcelChart> create, OfficeChartOptions? options) {
        var native = options as ExcelChartOptions;
        string? pivotTable = native?.PivotTableName == null ? null : ResolveChartPivotTable(native.PivotTableName);
        ExcelChart chart = create();
        if (pivotTable != null) chart.PivotSource(pivotTable, native!.PivotFormatId);
        chart = native?.ChartSheetName is { } chartSheetName
            ? _excelDocument.MoveChartToNewChartSheet(chart, chartSheetName)
            : chart;
        return ApplyChartAccessibility(chart, options);
    }

    private static ExcelChart ApplyChartAccessibility(ExcelChart chart, OfficeChartOptions? options) {
        if (options == null) return chart;
        if (options.Decorative) {
            chart.Decorative = true;
            return chart;
        }
        OfficeChartData? data = options.IncludeDataSummary && chart.TryGetChartData(out OfficeChartData read) ? read : null;
        string? alternativeText = OfficeChartAccessibility.ResolveAltText(options, chart.ChartType, data);
        if (alternativeText != null || !string.IsNullOrWhiteSpace(options.AltTextTitle))
            chart.ApplyAltText(alternativeText ?? string.Empty, string.IsNullOrWhiteSpace(options.AltTextTitle) ? null : options.AltTextTitle);
        return chart;
    }

    private string ResolveChartPivotTable(string pivotTableName) {
        if (string.IsNullOrWhiteSpace(pivotTableName))
            throw new ArgumentException("The pivot table name cannot be empty.", nameof(pivotTableName));
        string pivotTable = GetPivotTables()
            .FirstOrDefault(pivot => string.Equals(pivot.Name, pivotTableName, StringComparison.OrdinalIgnoreCase))?.Name
            ?? throw new InvalidOperationException($"Pivot table '{pivotTableName}' was not found on sheet '{Name}'.");
        string workbook = string.IsNullOrEmpty(_excelDocument.FilePath) ? "Book1.xlsx" : Path.GetFileName(_excelDocument.FilePath);
        return $"[{workbook}]{Name}!{pivotTable}";
    }
}
