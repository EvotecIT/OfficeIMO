namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>Adds an editable native chart with per-series chart kinds, axes, styles and optional explicit X values.</summary>
    /// <remarks>
    /// Histogram, Pareto, funnel and waterfall charts are calculated from the data's single series and written as classic charts
    /// that every version of Excel can edit; <see cref="ExcelChartOptions"/> holds their settings. Pass an
    /// <see cref="ExcelModernChartType"/> for the charts introduced in Excel 2016.
    /// </remarks>
    [PowerForge.Fluent.FluentScope]
    public ExcelChart AddChart(OfficeChartType type, ExcelChartData data, OfficeChartOptions? options = null) {
        ArgumentNullException.ThrowIfNull(data);
        if (IsCalculatedChartType(type)) {
            ExcelChartSeries source = SingleCalculatedSeries(type, data.Series, series => series.ChartType);
            if (source.PointExplosions != null)
                throw new NotSupportedException("Point explosions require a pie or doughnut chart.");
            return AddCalculatedChart(type, data.Categories, source.Values, source.SeriesColorArgb, options);
        }
        var native = options as ExcelChartOptions;
        return PlaceChart(() => AddChart(data, native?.Row ?? 1, native?.Column ?? 1,
            options?.Width, options?.Height, type, options?.Title), options);
    }

    /// <summary>Adds an editable chart linked to a worksheet range, including horizontal ranges and ranges on other sheets.</summary>
    /// <remarks>The descriptor defines headers and orientation. ExcelChartOptions.CachedData supplies an optional explicit cache.</remarks>
    [PowerForge.Fluent.FluentScope]
    public ExcelChart AddChart(OfficeChartType type, ExcelChartDataRange data, OfficeChartOptions? options = null) {
        var native = options as ExcelChartOptions;
        return PlaceChart(() => AddChart(data, native?.Row ?? 1, native?.Column ?? 1,
            options?.Width, options?.Height, type, native?.CachedData, options?.Title), options);
    }

    /// <summary>Adds an editable chart linked to an A1 range or a native table on this worksheet.</summary>
    /// <remarks>
    /// A1 references are parsed first; other strings resolve native table names. Table totals are excluded and native hidden
    /// headers are respected. ExcelChartOptions.PivotTableName links the chart to a pivot table as its pivot chart.
    /// </remarks>
    [PowerForge.Fluent.FluentScope]
    public ExcelChart AddChart(OfficeChartType type, string rangeOrTable, OfficeChartOptions? options = null) {
        if (string.IsNullOrWhiteSpace(rangeOrTable)) throw new ArgumentNullException(nameof(rangeOrTable));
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
        if (pivotTable != null) chart.SetPivotSource(pivotTable, native!.PivotFormatId);
        return native?.ChartSheetName is { } chartSheetName
            ? _excelDocument.MoveChartToNewChartSheet(chart, chartSheetName)
            : chart;
    }

    private string ResolveChartPivotTable(string pivotTableName) {
        if (string.IsNullOrWhiteSpace(pivotTableName))
            throw new ArgumentException("The pivot table name cannot be empty.", nameof(pivotTableName));
        return GetPivotTables()
            .FirstOrDefault(pivot => string.Equals(pivot.Name, pivotTableName, StringComparison.OrdinalIgnoreCase))?.Name
            ?? throw new InvalidOperationException($"Pivot table '{pivotTableName}' was not found on sheet '{Name}'.");
    }
}
