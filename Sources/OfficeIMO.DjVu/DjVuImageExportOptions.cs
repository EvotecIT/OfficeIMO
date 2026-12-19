using OfficeIMO.Drawing;

namespace OfficeIMO.DjVu;

/// <summary>Image settings for DjVu pages.</summary>
/// <remarks>
/// <see cref="OfficeImageExportOptions.Scale"/> 1 is 96 DPI whatever resolution the page declares; a 300 DPI scan is resampled
/// to a third of its native pixel size. <see cref="OfficeImageExportOptions.BackgroundColor"/> fills bitonal pages without a
/// background layer and must be opaque. SVG output embeds the page raster, so <see cref="OfficeImageExportOptions.SvgTextAsPaths"/>
/// must stay false.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class DjVuImageExportOptions : OfficeImageExportOptions {
    /// <summary>Default for <see cref="Gamma"/>: the conventional display gamma.</summary>
    public const double DefaultGamma = 2.2D;

    /// <summary>Default for <see cref="MaxWorkingBytes"/>: 256 MiB.</summary>
    public static long DefaultMaxWorkingBytes => 256L * 1024L * 1024L;

    /// <summary>Default for <see cref="MaxMaskPaintSamples"/>: 128 Mi samples.</summary>
    public static long DefaultMaxMaskPaintSamples => 128L * 1024L * 1024L;

    /// <summary>Largest raster the DjVu renderer allocates for one page.</summary>
    internal const long RendererMaxPixels = 50_000_000L;

    /// <summary>Creates DjVu image options with the shared defaults.</summary>
    public DjVuImageExportOptions() {
    }

    /// <summary>Native, unrotated page region with a bottom-left origin. Null renders the whole page.</summary>
    public DjVuRectangle? Region { get; set; }

    /// <summary>Which rotation the page image gets. Defaults to the page's declared display rotation.</summary>
    public DjVuImageRotation Rotation { get; set; } = DjVuImageRotation.Declared;

    /// <summary>Output device gamma, from 0.3 to 5. Defaults to <see cref="DefaultGamma"/>.</summary>
    public double Gamma { get; set; } = DefaultGamma;

    /// <summary>Sampling used when changing the composed page's resolution.</summary>
    public OfficeRasterResamplingMode Resampling { get; set; } = OfficeRasterResamplingMode.Area;

    /// <summary>Maximum retained codec and raster working bytes for one page, also capped by the load options.</summary>
    public long MaxWorkingBytes { get; set; } = DefaultMaxWorkingBytes;

    /// <summary>Maximum aggregate bitmap samples inspected while painting clipped mask placements, including overlap.</summary>
    public long MaxMaskPaintSamples { get; set; } = DefaultMaxMaskPaintSamples;

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public new DjVuImageExportOptions Clone() => (DjVuImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = CopyImageExportOptionsTo(new DjVuImageExportOptions());
        copy.Region = Region;
        copy.Rotation = Rotation;
        copy.Gamma = Gamma;
        copy.Resampling = Resampling;
        copy.MaxWorkingBytes = MaxWorkingBytes;
        copy.MaxMaskPaintSamples = MaxMaskPaintSamples;
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        RejectSvgTextAsPaths("DjVu");
        if (BackgroundColor.A != 255) throw new ArgumentException("DjVu page images require an opaque background.", nameof(BackgroundColor));
        if (MaxRasterPixels > RendererMaxPixels)
            throw new ArgumentOutOfRangeException(nameof(MaxRasterPixels), "The DjVu renderer allocates at most 50,000,000 pixels for one page.");
        if (!Enum.IsDefined(typeof(DjVuImageRotation), Rotation)) throw new ArgumentOutOfRangeException(nameof(Rotation));
        if (Gamma < 0.3 || Gamma > 5 || double.IsNaN(Gamma)) throw new ArgumentOutOfRangeException(nameof(Gamma));
        if (!Enum.IsDefined(typeof(OfficeRasterResamplingMode), Resampling)) throw new ArgumentOutOfRangeException(nameof(Resampling));
        if (MaxWorkingBytes < 1L) throw new ArgumentOutOfRangeException(nameof(MaxWorkingBytes));
        if (MaxMaskPaintSamples < 1L) throw new ArgumentOutOfRangeException(nameof(MaxMaskPaintSamples));
    }

    /// <summary>The native render settings for one page; density, pixel limit and background are set per page.</summary>
    internal DjVuRenderOptions CreateRenderOptions() => new DjVuRenderOptions {
        Region = Region,
        Rotation = Rotation,
        Gamma = Gamma,
        BackgroundColor = BackgroundColor,
        Resampling = Resampling,
        MaxPixels = MaxRasterPixels,
        PixelLimitName = nameof(MaxRasterPixels),
        MaxWorkingBytes = MaxWorkingBytes,
        MaxMaskPaintSamples = MaxMaskPaintSamples
    };
}

/// <summary>Rotation applied to a DjVu page image.</summary>
public enum DjVuImageRotation {
    /// <summary>Apply the page's declared display rotation.</summary>
    Declared = 0,
    /// <summary>Keep the page in its stored, unrotated orientation.</summary>
    None = 1
}
