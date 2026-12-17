namespace OfficeIMO;

/// <summary>Shared title, size and accessibility settings for an editable native chart.</summary>
[PowerForge.Fluent.Fluent]
public class OfficeChartOptions {
    /// <summary>Gets or sets the chart title. Null keeps the format's default title behavior.</summary>
    public string? Title { get; set; }

    /// <summary>Gets or sets the drawing width. Null keeps the format's default width.</summary>
    public OfficeLength? Width { get; set; }

    /// <summary>Gets or sets the drawing height. Null keeps the format's default height.</summary>
    public OfficeLength? Height { get; set; }

    /// <summary>Gets or sets the alternative text that describes the chart to assistive technology.</summary>
    public string? AltText { get; set; }

    /// <summary>
    /// Gets or sets the accessible title of the chart. <see cref="Title"/> is the visible title; this one is read by
    /// assistive technology.
    /// </summary>
    public string? AltTextTitle { get; set; }

    /// <summary>Gets or sets whether the chart is decorative, so assistive technology skips it.</summary>
    public bool Decorative { get; set; }

    /// <summary>
    /// Gets or sets whether a plain-text summary of the chart data (categories, series and values) is appended to
    /// <see cref="AltText"/>, or used as the alternative text when none is set.
    /// </summary>
    public bool IncludeDataSummary { get; set; }
}
