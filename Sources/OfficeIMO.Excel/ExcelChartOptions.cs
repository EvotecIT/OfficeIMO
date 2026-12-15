using OfficeIMO.Drawing;

namespace OfficeIMO.Excel;

/// <summary>Controls the title, size, worksheet anchor or chart sheet, and native range source of an editable Excel chart.</summary>
[PowerForge.Fluent.Fluent]
public class ExcelChartOptions : OfficeChartOptions {
    /// <summary>Gets or sets the one-based anchor row. Defaults to 1.</summary>
    public int Row { get; set; } = 1;

    /// <summary>Gets or sets the one-based anchor column. Defaults to 1.</summary>
    public int Column { get; set; } = 1;
    /// <summary>Gets or sets whether an A1 source includes a header row. Table sources use their native header setting.</summary>
    public bool HasHeaders { get; set; } = true;

    /// <summary>Gets or sets whether a named range or table source stores a snapshot cache. Formulas remain linked either way.</summary>
    public bool IncludeCachedData { get; set; } = true;

    /// <summary>Gets or sets an explicit cache for a range descriptor or series ranges. Null preserves a formula-only descriptor.</summary>
    public OfficeChartData? CachedData { get; set; }

    /// <summary>
    /// Gets or sets the name of a new chart sheet for the chart. When set, the chart fills a new chart sheet appended to the
    /// workbook instead of being anchored on the worksheet, and <see cref="Row"/>, <see cref="Column"/> and the size are
    /// not used. An empty name gives Excel's next ChartN name; other names are made valid and unique like worksheet names.
    /// Null, the default, anchors the chart on the worksheet.
    /// </summary>
    public string? ChartSheetName { get; set; }

    /// <summary>
    /// Gets or sets the pivot table on this worksheet that the chart belongs to, which makes it a pivot chart.
    /// Null, the default, adds an ordinary chart.
    /// </summary>
    public string? PivotTableName { get; set; }

    /// <summary>Gets or sets the pivot format id written with <see cref="PivotTableName"/>.</summary>
    public uint PivotFormatId { get; set; }

    /// <summary>
    /// Gets or sets whether histogram, Pareto, funnel and waterfall charts are calculated from the data and written as
    /// classic charts, which every version of Excel can edit and the PDF, HTML and image exports draw. False, the
    /// default, writes them in the Excel 2016 chart format. <see cref="Histogram"/>, <see cref="Funnel"/> and
    /// <see cref="Waterfall"/> apply to classic charts.
    /// </summary>
    public bool UseClassicChart { get; set; }

    /// <summary>Gets the settings used by classic <see cref="OfficeChartType.Histogram"/> charts.</summary>
    public ExcelHistogramChartOptions Histogram { get; } = new ExcelHistogramChartOptions();

    /// <summary>Gets the settings used by classic <see cref="OfficeChartType.Funnel"/> charts.</summary>
    public ExcelFunnelChartOptions Funnel { get; } = new ExcelFunnelChartOptions();

    /// <summary>Gets the settings used by classic <see cref="OfficeChartType.Waterfall"/> charts.</summary>
    public ExcelWaterfallChartOptions Waterfall { get; } = new ExcelWaterfallChartOptions();
}
