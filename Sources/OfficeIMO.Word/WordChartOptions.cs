namespace OfficeIMO.Word;

/// <summary>Controls the title, size and frame of an editable Word chart.</summary>
[PowerForge.Fluent.Fluent]
public sealed class WordChartOptions : OfficeChartOptions {
    /// <summary>Gets or sets whether the native chart frame has rounded corners.</summary>
    /// <remarks>
    /// Funnel, waterfall, box and whisker, treemap, sunburst, histogram and Pareto charts use the Office 2016 chart format,
    /// which has no rounded corners. Adding one with this option set throws <see cref="NotSupportedException"/>.
    /// </remarks>
    public bool RoundedCorners { get; set; }
}
