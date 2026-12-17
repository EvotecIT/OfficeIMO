using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Drawing;

namespace OfficeIMO.ChartForgeX;

/// <summary>Configures conversion from a ChartForgeX visual artifact to OfficeIMO document surfaces.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> set to <see cref="OfficeLossPolicy.Fail"/> throws <see cref="OfficeConversionException"/>
/// when the report lists an approximation or omission, such as a PNG fallback or an SVG feature the drawing cannot keep. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the SVG and placement payloads
/// together. The conversion writes no files and no culture-dependent values, so
/// <see cref="OfficeOutputOptions.FileConflict"/> does not apply and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeVisualConversionOptions : OfficeOutputOptions {
    private OfficeFontFaceCollection _fonts = new OfficeFontFaceCollection();

    /// <summary>Gets or sets core ChartForgeX topology rendering and raster encoding options. Null uses the ChartForgeX defaults; an assigned instance is used as it is.</summary>
    public VisualArtifactRenderOptions? RenderOptions { get; set; }

    /// <summary>Scoped licensed faces shared with chart preparation and document consumers.</summary>
    /// <remarks>These faces are supplied before SVG text measurement; no process-wide font registry is changed.</remarks>
    public OfficeFontFaceCollection Fonts {
        get => _fonts;
        set => _fonts = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Gets or sets SVG import behavior. The default preserves appearance, using PNG when vector import is incomplete.</summary>
    public OfficeVisualSvgPolicy SvgPolicy { get; set; } = OfficeVisualSvgPolicy.RasterizeWhenNeeded;

    /// <summary>Gets or sets how a visual fits explicit width and height bounds. The default preserves proportions.</summary>
    /// <remarks>Contain keeps the whole visual visible. Stretch explicitly permits distortion. Cover is unsupported because document placement does not clip the source.</remarks>
    public OfficeImageFit Fit { get; set; } = OfficeImageFit.Contain;

    /// <summary>Gets or sets the pixels per inch that size a visual without an explicit width or height. Defaults to 96, so one ChartForgeX pixel is 0.75 point.</summary>
    public double Dpi { get; set; } = 96D;

    /// <summary>Gets or sets an optional output width. Together with height this defines the fit bounds; alone it preserves proportions.</summary>
    public OfficeLength? Width { get; set; }

    /// <summary>Gets or sets an optional output height. Together with width this defines the fit bounds; alone it preserves proportions.</summary>
    public OfficeLength? Height { get; set; }

    /// <summary>Gets or sets the SVG importer element limit.</summary>
    public int MaxSvgElements { get; set; } = OfficeSvgDrawingReaderOptions.DefaultMaxElements;

    /// <summary>
    /// Gets or sets the maximum accepted SVG viewport width or height. The safe default is 8,192;
    /// increase this only for trusted input.
    /// </summary>
    public double MaxSvgViewportDimension { get; set; } = OfficeSvgDrawingReaderOptions.DefaultMaxViewportDimension;

    /// <summary>
    /// Gets or sets the maximum accepted SVG viewport area in pixels. The safe default is 16 megapixels;
    /// increase this only for trusted input.
    /// </summary>
    public double MaxSvgViewportPixels { get; set; } = OfficeSvgDrawingReaderOptions.DefaultMaxViewportPixels;

    /// <summary>Creates an independent copy. <see cref="RenderOptions"/> is a ChartForgeX type and is shared, not copied.</summary>
    public OfficeVisualConversionOptions Clone() => (OfficeVisualConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var clone = new OfficeVisualConversionOptions {
            RenderOptions = RenderOptions,
            SvgPolicy = SvgPolicy,
            Fit = Fit,
            Dpi = Dpi,
            Width = Width,
            Height = Height,
            MaxSvgElements = MaxSvgElements,
            MaxSvgViewportDimension = MaxSvgViewportDimension,
            MaxSvgViewportPixels = MaxSvgViewportPixels,
            Fonts = Fonts.Clone()
        };
        CopyOutputOptionsTo(clone);
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Office visual");
        if (!Enum.IsDefined(typeof(OfficeVisualSvgPolicy), SvgPolicy)) throw new ArgumentOutOfRangeException(nameof(SvgPolicy), SvgPolicy, "Unknown SVG fidelity policy.");
        if (Fit != OfficeImageFit.Contain && Fit != OfficeImageFit.Stretch)
            throw new ArgumentOutOfRangeException(nameof(Fit), Fit, "Visuals support Contain or Stretch; cropping is not supported.");
        ValidatePositiveFinite(Dpi, nameof(Dpi));
        if (Width is { } width) ValidatePositiveFinite(width.ToPoints(), nameof(Width));
        if (Height is { } height) ValidatePositiveFinite(height.ToPoints(), nameof(Height));
        if (MaxSvgElements <= 0 || MaxSvgElements > OfficeSvgDrawingReaderOptions.MaxAllowedElements) {
            throw new ArgumentOutOfRangeException(nameof(MaxSvgElements), MaxSvgElements, "SVG element limit is outside the supported range.");
        }
        ValidateSvgLimit(MaxSvgViewportDimension, OfficeSvgDrawingReaderOptions.MaxAllowedViewportDimension, nameof(MaxSvgViewportDimension));
        ValidateSvgLimit(MaxSvgViewportPixels, OfficeSvgDrawingReaderOptions.MaxAllowedViewportPixels, nameof(MaxSvgViewportPixels));
    }

    /// <summary>The validated copy one conversion works on.</summary>
    internal static OfficeVisualConversionOptions Snapshot(OfficeVisualConversionOptions? options) {
        OfficeVisualConversionOptions snapshot = options?.Clone() ?? new OfficeVisualConversionOptions();
        snapshot.Validate();
        return snapshot;
    }

    internal (double Width, double Height) ResolveSize(double sourceWidth, double sourceHeight) {
        ValidatePositiveFinite(sourceWidth, nameof(sourceWidth));
        ValidatePositiveFinite(sourceHeight, nameof(sourceHeight));
        double? width = Width?.ToPoints(), height = Height?.ToPoints();
        if (width.HasValue && height.HasValue) {
            var placement = OfficeImagePlacement.Fit(sourceWidth, sourceHeight, 0D, 0D,
                width.Value, height.Value, Fit);
            return (placement.Width, placement.Height);
        }
        if (width.HasValue) return (width.Value, width.Value * sourceHeight / sourceWidth);
        if (height.HasValue) return (height.Value * sourceWidth / sourceHeight, height.Value);
        double pointsPerPixel = 72D / Dpi;
        return (sourceWidth * pointsPerPixel, sourceHeight * pointsPerPixel);
    }

    private static void ValidatePositiveFinite(double value, string parameterName) {
        if (value <= 0D || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(parameterName, value, "Value must be positive and finite.");
        }
    }

    private static void ValidateSvgLimit(double value, double maximum, string parameterName) {
        ValidatePositiveFinite(value, parameterName);
        if (value > maximum) {
            throw new ArgumentOutOfRangeException(parameterName, value, "SVG limit exceeds the supported hard maximum.");
        }
    }
}
