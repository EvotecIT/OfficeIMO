namespace OfficeIMO.IWork;

/// <summary>A linked, unstacked two-dimensional column chart on a Numbers sheet.</summary>
public sealed class IWorkNumbersChart {
    internal IWorkNumbersChart(IWorkObjectIdentity identity, IWorkObjectIdentity sourceTableIdentity,
        int headerRow, int lastDataRow, int categoryColumn, int lastSeriesColumn,
        string? title, bool hasLegend, bool showCategoryLabels, bool showValueLabels,
        IWorkGeometry geometry) {
        SourceIdentity = identity;
        SourceTableIdentity = sourceTableIdentity;
        HeaderRow = headerRow;
        LastDataRow = lastDataRow;
        CategoryColumn = categoryColumn;
        LastSeriesColumn = lastSeriesColumn;
        Title = title;
        HasLegend = hasLegend;
        ShowCategoryLabels = showCategoryLabels;
        ShowValueLabels = showValueLabels;
        Geometry = geometry;
    }

    /// <summary>Gets the native identity of the chart drawable.</summary>
    public IWorkObjectIdentity SourceIdentity { get; }
    /// <summary>Gets the native identity of the chart's linked table.</summary>
    public IWorkObjectIdentity SourceTableIdentity { get; }
    /// <summary>Gets the one-based table row containing the series names.</summary>
    public int HeaderRow { get; }
    /// <summary>Gets the one-based final data row. Data starts immediately below the header.</summary>
    public int LastDataRow { get; }
    /// <summary>Gets the one-based category column. Series columns immediately follow it.</summary>
    public int CategoryColumn { get; }
    /// <summary>Gets the one-based final series column.</summary>
    public int LastSeriesColumn { get; }
    /// <summary>Gets the visible title, when present.</summary>
    public string? Title { get; }
    /// <summary>Gets whether the chart shows a legend.</summary>
    public bool HasLegend { get; }
    /// <summary>Gets whether the chart shows category axis labels.</summary>
    public bool ShowCategoryLabels { get; }
    /// <summary>Gets whether the chart shows value axis labels.</summary>
    public bool ShowValueLabels { get; }
    /// <summary>Gets the frame of the chart on the source sheet in points.</summary>
    public IWorkGeometry Geometry { get; }
}
