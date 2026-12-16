namespace OfficeIMO.ChartForgeX;

/// <summary>Describes one ChartForgeX artifact region in the coordinates of the converted visual.</summary>
public sealed class OfficeVisualRegion {
    internal OfficeVisualRegion(string id, string kind, string label, string? altText, string? href,
        double? left, double? top, double? width, double? height, IReadOnlyDictionary<string, string> metadata) {
        Id = id;
        Kind = kind;
        Label = label;
        AltText = altText;
        Href = href;
        LeftPoints = left;
        TopPoints = top;
        WidthPoints = width;
        HeightPoints = height;
        Metadata = metadata;
    }

    /// <summary>Gets the stable region identifier.</summary>
    public string Id { get; }

    /// <summary>Gets the product-neutral region kind.</summary>
    public string Kind { get; }

    /// <summary>Gets the display label.</summary>
    public string Label { get; }

    /// <summary>Gets an optional accessible text alternative.</summary>
    public string? AltText { get; }

    /// <summary>Gets an optional region navigation target.</summary>
    public string? Href { get; }

    /// <summary>Gets the distance of the region from the visual's left edge, when the source gives bounds.</summary>
    public OfficeLength? Left => ToLength(LeftPoints);

    /// <summary>Gets the distance of the region from the visual's top edge, when the source gives bounds.</summary>
    public OfficeLength? Top => ToLength(TopPoints);

    /// <summary>Gets the region width, when the source gives bounds.</summary>
    public OfficeLength? Width => ToLength(WidthPoints);

    /// <summary>Gets the region height, when the source gives bounds.</summary>
    public OfficeLength? Height => ToLength(HeightPoints);

    /// <summary>Gets region metadata copied from the source artifact.</summary>
    public IReadOnlyDictionary<string, string> Metadata { get; }

    internal double? LeftPoints { get; }

    internal double? TopPoints { get; }

    internal double? WidthPoints { get; }

    internal double? HeightPoints { get; }

    private static OfficeLength? ToLength(double? points) => points is double value ? OfficeLength.Points(value) : null;
}
