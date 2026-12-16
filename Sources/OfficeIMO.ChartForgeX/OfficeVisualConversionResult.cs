using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Drawing;

namespace OfficeIMO.ChartForgeX;

/// <summary>Contains reusable Office representations and metadata for one ChartForgeX visual artifact.</summary>
public sealed class OfficeVisualConversionResult {
    private readonly byte[] _svgBytes;
    private readonly byte[] _placementBytes;

    internal OfficeVisualConversionResult(
        VisualArtifact? artifact,
        string id,
        string title,
        byte[] svgBytes,
        byte[] placementBytes,
        OfficeImageFormat placementFormat,
        OfficeDrawing drawing,
        double widthPoints,
        double heightPoints,
        string altText,
        bool decorative,
        OfficeVisualSvgPolicy svgPolicy,
        OfficeLossPolicy lossPolicy,
        IReadOnlyList<OfficeVisualRegion> regions,
        OfficeVisualConversionReport report) {
        Artifact = artifact;
        Id = id;
        Title = title;
        _svgBytes = svgBytes;
        _placementBytes = placementBytes;
        PlacementFormat = placementFormat;
        Drawing = drawing;
        WidthPoints = widthPoints;
        HeightPoints = heightPoints;
        AltText = altText;
        Decorative = decorative;
        SvgPolicy = svgPolicy;
        LossPolicy = lossPolicy;
        Regions = regions;
        Report = report;
    }

    /// <summary>Gets the source visual artifact.</summary>
    public VisualArtifact? Artifact { get; }

    /// <summary>Gets the stable visual identifier.</summary>
    public string Id { get; }

    /// <summary>Gets the visual title when one was supplied.</summary>
    public string Title { get; }

    /// <summary>Gets the Office drawing representation used by PDF and drawing consumers.</summary>
    public OfficeDrawing Drawing { get; }

    /// <summary>Gets the format of the payload used by image-based Office placements: <see cref="OfficeImageFormat.Svg"/> or <see cref="OfficeImageFormat.Png"/>.</summary>
    public OfficeImageFormat PlacementFormat { get; }

    /// <summary>Gets the content type of the payload used by image-based Office placements.</summary>
    public string PlacementContentType => PlacementFormat == OfficeImageFormat.Svg ? "image/svg+xml" : "image/png";

    /// <summary>Gets the file extension of the payload used by image-based Office placements.</summary>
    public string PlacementFileExtension => PlacementFormat == OfficeImageFormat.Svg ? ".svg" : ".png";

    /// <summary>Gets the resolved output width.</summary>
    public OfficeLength Width => OfficeLength.Points(WidthPoints);

    /// <summary>Gets the resolved output height.</summary>
    public OfficeLength Height => OfficeLength.Points(HeightPoints);

    internal double WidthPoints { get; }

    internal double HeightPoints { get; }

    /// <summary>Gets the resolved accessible description used by document placement helpers. Empty for a decorative visual.</summary>
    public string AltText { get; }

    /// <summary>Gets the accessible title used by document placement helpers: the visual title, or its identifier when it has none. Empty for a decorative visual.</summary>
    public string AltTextTitle => Decorative ? string.Empty : string.IsNullOrWhiteSpace(Title) ? Id : Title;

    /// <summary>Gets whether the source visual is decorative and should be omitted from accessibility structure.</summary>
    public bool Decorative { get; }

    /// <summary>Gets the SVG drawing policy selected for this conversion.</summary>
    public OfficeVisualSvgPolicy SvgPolicy { get; }

    /// <summary>The loss policy of the conversion, which placements that lose more fidelity apply as well.</summary>
    internal OfficeLossPolicy LossPolicy { get; }

    /// <summary>Gets artifact regions transformed to Office point coordinates.</summary>
    public IReadOnlyList<OfficeVisualRegion> Regions { get; }

    /// <summary>Gets the conversion fidelity report.</summary>
    public OfficeVisualConversionReport Report { get; }

    /// <summary>Gets an independent copy of the rendered SVG payload.</summary>
    public byte[] SvgBytes => (byte[])_svgBytes.Clone();

    /// <summary>Gets an independent copy of the payload selected for Word, Excel, and PowerPoint placement.</summary>
    public byte[] PlacementBytes => (byte[])_placementBytes.Clone();

    /// <summary>Returns a resized representation without rendering or importing the source again.</summary>
    /// <param name="width">Target width, or the containing box width when height is supplied.</param>
    /// <param name="height">Optional containing box height. When omitted, proportions are preserved.</param>
    /// <param name="fit">Contain preserves proportions; Stretch explicitly permits distortion.</param>
    /// <remarks>Payload bytes, accessibility and fidelity diagnostics are retained. Resizing scales existing text; prepare again for a different chart layout or typography.</remarks>
    public OfficeVisualConversionResult WithSize(OfficeLength width, OfficeLength? height = null,
        OfficeImageFit fit = OfficeImageFit.Contain) {
        var options = new OfficeVisualConversionOptions { Width = width, Height = height, Fit = fit };
        var size = options.ResolveSize(WidthPoints, HeightPoints);
        var drawing = new OfficeDrawing(size.Width, size.Height);
        double scaleX = size.Width / WidthPoints, scaleY = size.Height / HeightPoints;
        drawing.AddEffectDrawing(Drawing, OfficeTransform.Scale(scaleX, scaleY));
        var regions = new List<OfficeVisualRegion>(Regions.Count);
        foreach (var region in Regions) regions.Add(new OfficeVisualRegion(
            region.Id, region.Kind, region.Label, region.AltText, region.Href,
            region.LeftPoints * scaleX, region.TopPoints * scaleY, region.WidthPoints * scaleX, region.HeightPoints * scaleY, region.Metadata));
        return new OfficeVisualConversionResult(Artifact, Id, Title, _svgBytes, _placementBytes, PlacementFormat,
            drawing, size.Width, size.Height, AltText, Decorative, SvgPolicy, LossPolicy, regions.AsReadOnly(), Report);
    }
}
