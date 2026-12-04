namespace OfficeIMO.Jupyter.Markdown;

/// <summary>A native chart preview shared by the static and optional interactive exporters.</summary>
internal sealed record JupyterChartPreview(string ImageUri, double Width, double Height, string? Title, string Producer,
    IReadOnlyList<JupyterChartMark>? Marks) {
    internal string Label => string.IsNullOrWhiteSpace(Title) ? Producer + " chart" : Title!;
}

/// <summary>A rectangular hit region in drawing coordinates and its saved data label.</summary>
internal readonly record struct JupyterChartMark(double X, double Y, double Width, double Height, string Label);
