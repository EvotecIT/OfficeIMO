namespace OfficeIMO.Excel;

/// <summary>Settings of a histogram chart. Without a bin count or width, the number of bins is the square root of the number of values.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ExcelHistogramChartOptions {
    /// <summary>Gets or sets the number of equal-width bins. Cannot be combined with <see cref="BinWidth"/>.</summary>
    public int? BinCount { get; set; }

    /// <summary>Gets or sets the width of each bin. Cannot be combined with <see cref="BinCount"/>.</summary>
    public double? BinWidth { get; set; }
}

/// <summary>Settings of a funnel chart.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ExcelFunnelChartOptions {
    /// <summary>Gets or sets whether stages are ordered from the largest to the smallest value. False keeps the source order.</summary>
    public bool SortDescending { get; set; } = true;
}

/// <summary>Settings of a waterfall chart.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ExcelWaterfallChartOptions {
    /// <summary>Gets or sets whether a final column shows the resulting total.</summary>
    public bool IncludeTotal { get; set; } = true;

    /// <summary>Gets or sets the category label of the final total column.</summary>
    public string TotalLabel { get; set; } = "Total";
}
