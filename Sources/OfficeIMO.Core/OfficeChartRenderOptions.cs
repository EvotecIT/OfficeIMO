namespace OfficeIMO;

/// <summary>
/// How charts are drawn by the shared chart renderer, image exports and PDF exports.
/// </summary>
/// <remarks>
/// Every export reports a chart it skips with an <c>unsupported-chart</c> warning
/// (<see cref="OfficeDiagnosticCodes.UnsupportedChart"/>), a chart it draws as a flat picture with a
/// <c>chart-flattened</c> warning (<see cref="OfficeDiagnosticCodes.ChartFlattened"/>) and each approximation with a
/// <c>chart-approximation</c> warning (<see cref="OfficeDiagnosticCodes.ChartApproximation"/>). The source format is in
/// <see cref="OfficeDiagnostic.Format"/>. Formatting that every fidelity draws as an approximation, such as a number
/// format drawn as General, is also reported as <c>chart-approximation</c>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeChartRenderOptions {
    /// <summary>
    /// What to do with formatting the shared chart renderer cannot reproduce exactly.
    /// The default is <see cref="OfficeChartFidelity.Strict"/>.
    /// </summary>
    public OfficeChartFidelity Fidelity { get; set; } = OfficeChartFidelity.Strict;

    /// <summary>
    /// Style that replaces each chart's own style, or null to draw every chart with the style read from its source.
    /// </summary>
    public OfficeChartStyle? Style { get; set; }

    /// <summary>
    /// Layout that replaces each chart's own layout, or null to draw every chart with the layout read from its source.
    /// </summary>
    public OfficeChartLayout? Layout { get; set; }

    /// <summary>
    /// Whether a chart smaller than 240 by 150 points is drawn on a canvas of at least that size so its labels stay
    /// legible. The default is <see langword="true"/>; exports that must keep the source frame size turn it off.
    /// A chart read from an Office file keeps its own size, as Office draws it, unless this is turned on explicitly.
    /// </summary>
    public bool ExpandToMinimumCanvas { get => MinimumCanvas ?? true; set => MinimumCanvas = value; }

    /// <summary>The setting of the caller, or null when the chart decides.</summary>
    internal bool? MinimumCanvas { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OfficeChartRenderOptions Clone() => new() {
        Fidelity = Fidelity,
        Style = Style,
        Layout = Layout,
        MinimumCanvas = MinimumCanvas,
        Culture = Culture
    };

    /// <summary>
    /// The culture of the export the chart is drawn for, which formats axis, data and trendline labels. Exports set it
    /// from <see cref="OfficeOutputOptions.Culture"/>; null writes invariant text.
    /// </summary>
    internal System.Globalization.CultureInfo? Culture { get; set; }

    internal void Validate() {
        if (!Enum.IsDefined(typeof(OfficeChartFidelity), Fidelity))
            throw new ArgumentOutOfRangeException(nameof(Fidelity));
    }
}
