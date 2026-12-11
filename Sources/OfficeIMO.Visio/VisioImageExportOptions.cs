using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Options for dependency-free Visio page image export to raster formats and SVG.</summary>
/// <remarks>
/// <see cref="OfficeImageExportOptions.Scale"/> 1 renders 96 pixels per physical page inch, after the page's drawing scale.
/// <see cref="OfficeImageExportOptions.PageSelector"/> accepts page numbers and page names.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class VisioImageExportOptions : OfficeImageExportOptions {
    /// <summary>Parts of the page drawn into the image. Defaults to <see cref="VisioImageContent.All"/>.</summary>
    public VisioImageContent Content { get; set; } = VisioImageContent.All;

    /// <summary>Layer selection for SVG and raster output. Defaults to visible screen layers.</summary>
    public VisioLayerRenderMode LayerMode { get; set; } = VisioLayerRenderMode.Visible;

    /// <summary>Whether connector labels are nudged away from page edges, shapes, and earlier labels.</summary>
    public bool ResolveConnectorLabelOverlaps { get; set; } = true;

    /// <summary>Supersampling factor, 1 to 4, used for smoother raster output. SVG output ignores it.</summary>
    public int Supersampling { get; set; } = 3;

    /// <summary>Whether SVG output starts with an XML declaration. Raster output ignores it.</summary>
    public bool IncludeSvgXmlDeclaration { get; set; }

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public new VisioImageExportOptions Clone() => (VisioImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        VisioImageExportOptions clone = CopyImageExportOptionsTo(new VisioImageExportOptions());
        clone.Content = Content;
        clone.LayerMode = LayerMode;
        clone.ResolveConnectorLabelOverlaps = ResolveConnectorLabelOverlaps;
        clone.Supersampling = Supersampling;
        clone.IncludeSvgXmlDeclaration = IncludeSvgXmlDeclaration;
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        RejectSvgTextAsPaths("Visio");
        if ((Content & ~VisioImageContent.All) != 0) throw new ArgumentOutOfRangeException(nameof(Content));
        if (!Enum.IsDefined(typeof(VisioLayerRenderMode), LayerMode)) throw new ArgumentOutOfRangeException(nameof(LayerMode));
        if (Format.IsRaster() && (Supersampling < 1 || Supersampling > 4)) {
            throw new ArgumentOutOfRangeException(nameof(Supersampling), "Supersampling must be between 1 and 4.");
        }
    }
}

/// <summary>Parts of a Visio page drawn into an exported image.</summary>
[Flags]
public enum VisioImageContent {
    /// <summary>Only shape geometry, fills, lines and images.</summary>
    None = 0,

    /// <summary>Text inside shapes.</summary>
    ShapeText = 1,

    /// <summary>Connector labels.</summary>
    ConnectorLabels = 2,

    /// <summary>Vector artwork projected from built-in OfficeIMO stencil metadata.</summary>
    StencilArtwork = 4,

    /// <summary>Everything above. The default.</summary>
    All = ShapeText | ConnectorLabels | StencilArtwork
}
