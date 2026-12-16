using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Controls the cached Visio page projection into point-sized shared Drawing scenes.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> <see cref="OfficeLossPolicy.Fail"/> throws when the report contains an approximation,
/// omission or unassessed feature; the default returns the drawing. The projection writes no file and reports no progress, so
/// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class VisioDrawingOptions : OfficeOutputOptions {
    /// <summary>Optional source name recorded in the operation report.</summary>
    public string? SourceName { get; set; }

    /// <summary>Layer selection. The default selects printable content independently of screen visibility.</summary>
    public VisioLayerRenderMode LayerMode { get; set; } = VisioLayerRenderMode.Printable;

    /// <summary>Maximum source page count and pages in a single background composition chain. Default: 1,000.</summary>
    public int MaxPages { get; set; } = 1000;

    /// <summary>Maximum shapes and connectors visited, including excluded layers. Default: 100,000.</summary>
    public int MaxShapes { get; set; } = 100_000;

    /// <summary>Maximum cached or generated geometry points projected across all pages. Default: 1,000,000.</summary>
    public int MaxGeometryPoints { get; set; } = 1_000_000;

    /// <summary>Maximum decoded bitmap pixels retained across all projected image instances. Default: 64 million.</summary>
    public long MaxTotalImagePixels { get; set; } = 64_000_000;

    /// <summary>Maximum PNG payload bytes retained across all projected image instances. Default: 128 MiB.</summary>
    public long MaxTotalImageBytes { get; set; } = 128 * 1024 * 1024;

    /// <summary>Caller-supplied font faces used by the returned scenes before platform fallback.</summary>
    public OfficeFontFaceCollection Fonts { get; } = new();

    /// <summary>Optional shared text shaping provider.</summary>
    public IOfficeTextShapingProvider? TextShapingProvider { get; set; }

    /// <summary>Optional BCP 47 language hint passed to the shared text shaper.</summary>
    public string? TextShapingLanguage { get; set; }

    // Bridges can assess clipping against the resources used by their final renderer.
    internal OfficeDrawingTextMetrics? LayoutMetrics { get; set; }

    /// <summary>Creates independent operation settings and a detached font collection.</summary>
    public VisioDrawingOptions Clone() => (VisioDrawingOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new VisioDrawingOptions {
            SourceName = SourceName, LayerMode = LayerMode, MaxPages = MaxPages,
            MaxShapes = MaxShapes, MaxGeometryPoints = MaxGeometryPoints,
            MaxTotalImagePixels = MaxTotalImagePixels, MaxTotalImageBytes = MaxTotalImageBytes,
            TextShapingProvider = TextShapingProvider,
            TextShapingLanguage = TextShapingLanguage, LayoutMetrics = LayoutMetrics
        };
        copy.Fonts.AddRange(Fonts);
        copy.Fonts.FontProgramProvider = Fonts.FontProgramProvider;
        copy.Fonts.FontVariationResolver = Fonts.FontVariationResolver;
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Visio drawing projection");
        if (Progress != null) throw new ArgumentException("Visio drawing projection reports no progress, so Progress must stay null.", nameof(Progress));
        if (SourceName != null && string.IsNullOrWhiteSpace(SourceName)) throw new ArgumentException("Source name cannot be empty.", nameof(SourceName));
        if (!Enum.IsDefined(typeof(VisioLayerRenderMode), LayerMode)) throw new ArgumentOutOfRangeException(nameof(LayerMode));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxPages, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxShapes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxGeometryPoints, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalImagePixels, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalImageBytes, 1);
    }

    internal static VisioDrawingOptions Snapshot(VisioDrawingOptions? options) {
        VisioDrawingOptions copy = options?.Clone() ?? new VisioDrawingOptions();
        copy.Validate();
        return copy;
    }
}
