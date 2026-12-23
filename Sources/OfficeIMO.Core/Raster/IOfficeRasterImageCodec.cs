namespace OfficeIMO.Drawing;

/// <summary>Optional image-codec boundary for formats not decoded by the dependency-free Drawing core.</summary>
public interface IOfficeRasterImageCodec {
    /// <summary>Attempts to decode encoded image bytes into an RGBA raster.</summary>
    bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image);
}

/// <summary>Options for rasterizing an Office drawing with an optional image codec.</summary>
internal sealed class OfficeDrawingRasterRenderOptions {
    /// <summary>Output scale. Defaults to 1.</summary>
    public double Scale { get; set; } = 1D;
    /// <summary>Optional canvas background.</summary>
    public OfficeColor? Background { get; set; }
    /// <summary>Optional decoder for formats not handled by the dependency-free core.</summary>
    public IOfficeRasterImageCodec? ImageCodec { get; set; }
    /// <summary>Throws when an image cannot be decoded or exceeds the raster limit, instead of omitting it.</summary>
    public bool ThrowOnImageDecodeFailure { get; set; }
    /// <summary>Optional host text shaper used for complex-script glyph positioning.</summary>
    public IOfficeTextShapingProvider? TextShapingProvider { get; set; }
    /// <summary>Optional BCP 47 language hint passed to the text shaper.</summary>
    public string? TextShapingLanguage { get; set; }
    /// <summary>Optional sink for fidelity diagnostics discovered while rasterizing the drawing.</summary>
    public System.Collections.Generic.ICollection<OfficeDiagnostic>? DiagnosticSink { get; set; }
    /// <summary>Optional source label attached to rasterization diagnostics.</summary>
    public string? DiagnosticSource { get; set; }
    /// <summary>Maximum pixels allowed for the output and every nested raster surface.</summary>
    public long MaxRasterPixels { get; set; } = OfficeImageExportOptions.DefaultMaxRasterPixels;
    /// <summary>Maximum polygon edge checks while painting through non-antialiased clips on one raster canvas.</summary>
    public long MaxClipEdgeChecks { get; set; } = 100_000_000L;
    /// <summary>Cancellation observed between drawing elements and nested render stages.</summary>
    public System.Threading.CancellationToken CancellationToken { get; set; }
    /// <summary>
    /// Applies the raster conventions PDF viewers share: stroke adjustment, whole-pixel text baselines and
    /// PDF image sampling (box-filtered downscaling, filtered upscaling below 400% and pixel-snapped edges). As viewers do,
    /// an element whose coverage work exceeds the raster limit is omitted (recorded in <see cref="DiagnosticSink"/>) instead
    /// of failing the render.
    /// </summary>
    internal bool PdfRasterConventions { get; set; }
    /// <summary>Pixels the surface starts from instead of <see cref="Background"/>; the same size as the surface.</summary>
    internal OfficeRasterImage? InitialSurface { get; set; }
    /// <summary>Only the alpha of the result is read.</summary>
    internal bool RendersCoverageOnly { get; set; }
    internal OfficeRasterTransformedTextBudget? TransformedTextBudget { get; set; }
    /// <summary>Bounds cumulative paint work for untrusted SVG image normalization.</summary>
    internal bool LimitRasterPaintWork { get; set; }
    /// <summary>Decoded and prefiltered images kept between renders of the same drawing.</summary>
    internal OfficeRasterImageCache? ImageCache { get; set; }
    /// <summary>Font scope inherited by a retained drawing rendered as a standalone surface.</summary>
    internal OfficeFontFaceCollection? InheritedFonts { get; set; }
}
