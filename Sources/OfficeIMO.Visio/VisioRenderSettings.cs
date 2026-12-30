using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>Resolved per-page settings the native raster renderer works with, built from a validated export snapshot.</summary>
    internal sealed class VisioRasterRenderSettings {
        internal VisioInheritedGeometryBudget InheritedGeometry { get; } = new VisioInheritedGeometryBudget();
        internal double PixelsPerInch { get; set; } = 96D;
        internal Color? BackgroundColor { get; set; } = Color.White;
        internal bool RenderText { get; set; } = true;
        internal VisioLayerRenderMode LayerMode { get; set; } = VisioLayerRenderMode.Visible;
        internal OfficeFontFaceCollection Fonts { get; set; } = new OfficeFontFaceCollection();
        internal IOfficeTextShapingProvider? TextShapingProvider { get; set; }
        internal string? TextShapingLanguage { get; set; }
        internal CancellationToken CancellationToken { get; set; }
        internal bool RenderStencilArtwork { get; set; } = true;
        internal bool RenderConnectorLabels { get; set; } = true;
        internal bool ResolveConnectorLabelOverlaps { get; set; } = true;
        internal int Supersampling { get; set; } = 3;
        internal IOfficeRasterImageCodec? ImageCodec { get; set; }
        internal ICollection<OfficeDiagnostic>? ImageDiagnostics { get; set; }
        internal string? ImageDiagnosticSource { get; set; }
    }

    /// <summary>Resolved per-page settings the SVG renderer works with, built from a validated export snapshot.</summary>
    internal sealed class VisioSvgRenderSettings {
        internal VisioInheritedGeometryBudget InheritedGeometry { get; } = new VisioInheritedGeometryBudget();
        internal double PixelsPerInch { get; set; } = 96D;
        internal Color? BackgroundColor { get; set; } = Color.White;
        internal bool RenderText { get; set; } = true;
        internal VisioLayerRenderMode LayerMode { get; set; } = VisioLayerRenderMode.Visible;
        internal OfficeFontFaceCollection Fonts { get; set; } = new OfficeFontFaceCollection();
        internal bool RenderStencilArtwork { get; set; } = true;
        internal bool RenderConnectorLabels { get; set; } = true;
        internal bool ResolveConnectorLabelOverlaps { get; set; } = true;
        internal bool IncludeXmlDeclaration { get; set; }
        internal string? ResourceIdPrefix { get; set; }
        internal IOfficeRasterImageCodec? ImageCodec { get; set; }
        internal ICollection<OfficeDiagnostic>? ImageDiagnostics { get; set; }
        internal string? ImageDiagnosticSource { get; set; }
        internal CancellationToken CancellationToken { get; set; }
    }
}
