using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Drawing;

namespace OfficeIMO.ChartForgeX;

/// <summary>Configures conversion from a ChartForgeX visual artifact to OfficeIMO document surfaces.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> set to <see cref="OfficeLossPolicy.Fail"/> throws when the report lists an
/// approximation or omission. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the SVG and placement payloads
/// together. The conversion writes no files and no culture-dependent values, so
/// <see cref="OfficeOutputOptions.FileConflict"/> does not apply and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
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

    /// <summary>Gets or sets the conversion factor from ChartForgeX pixels to Office points. Defaults to 0.75.</summary>
    public double PointsPerPixel { get; set; } = 0.75D;

    /// <summary>Gets or sets an optional output width in points. Together with height this defines the fit bounds; alone it preserves proportions.</summary>
    public double? WidthPoints { get; set; }

    /// <summary>Gets or sets an optional output height in points. Together with width this defines the fit bounds; alone it preserves proportions.</summary>
    public double? HeightPoints { get; set; }

    /// <summary>Gets or sets the SVG importer element limit.</summary>
    public int MaxSvgElements { get; set; } = OfficeSvgDrawingReaderOptions.DefaultMaximumElements;

    /// <summary>
    /// Gets or sets the maximum accepted SVG viewport width or height. The safe default is 8,192;
    /// increase this only for trusted input.
    /// </summary>
    public double MaxSvgViewportDimension { get; set; } = OfficeSvgDrawingReaderOptions.DefaultMaximumViewportDimension;

    /// <summary>
    /// Gets or sets the maximum accepted SVG viewport area in pixels. The safe default is 16 megapixels;
    /// increase this only for trusted input.
    /// </summary>
    public double MaxSvgViewportPixels { get; set; } = OfficeSvgDrawingReaderOptions.DefaultMaximumViewportPixels;

    /// <summary>Creates an independent copy. <see cref="RenderOptions"/> is a ChartForgeX type and is shared, not copied.</summary>
    public OfficeVisualConversionOptions Clone() => (OfficeVisualConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var clone = new OfficeVisualConversionOptions {
            RenderOptions = RenderOptions,
            SvgPolicy = SvgPolicy,
            Fit = Fit,
            PointsPerPixel = PointsPerPixel,
            WidthPoints = WidthPoints,
            HeightPoints = HeightPoints,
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
        ValidatePositiveFinite(PointsPerPixel, nameof(PointsPerPixel));
        if (WidthPoints.HasValue) ValidatePositiveFinite(WidthPoints.Value, nameof(WidthPoints));
        if (HeightPoints.HasValue) ValidatePositiveFinite(HeightPoints.Value, nameof(HeightPoints));
        if (MaxSvgElements <= 0 || MaxSvgElements > OfficeSvgDrawingReaderOptions.MaximumAllowedElements) {
            throw new ArgumentOutOfRangeException(nameof(MaxSvgElements), MaxSvgElements, "SVG element limit is outside the supported range.");
        }
        ValidateSvgLimit(MaxSvgViewportDimension, OfficeSvgDrawingReaderOptions.MaximumAllowedViewportDimension, nameof(MaxSvgViewportDimension));
        ValidateSvgLimit(MaxSvgViewportPixels, OfficeSvgDrawingReaderOptions.MaximumAllowedViewportPixels, nameof(MaxSvgViewportPixels));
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
        if (WidthPoints.HasValue && HeightPoints.HasValue) {
            var placement = OfficeImagePlacement.Fit(sourceWidth, sourceHeight, 0D, 0D,
                WidthPoints.Value, HeightPoints.Value, Fit);
            return (placement.Width, placement.Height);
        }
        if (WidthPoints.HasValue) return (WidthPoints.Value, WidthPoints.Value * sourceHeight / sourceWidth);
        if (HeightPoints.HasValue) return (HeightPoints.Value * sourceWidth / sourceHeight, HeightPoints.Value);
        return (sourceWidth * PointsPerPixel, sourceHeight * PointsPerPixel);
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
