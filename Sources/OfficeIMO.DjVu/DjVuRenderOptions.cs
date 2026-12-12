using OfficeIMO.Drawing;

namespace OfficeIMO.DjVu;

/// <summary>Bounded page rendering settings, captured at the start of an operation.</summary>
public sealed class DjVuRenderOptions {
    /// <summary>Output resolution. Null uses the page's declared DPI.</summary>
    public int? Dpi { get; set; }
    /// <summary>Native, unrotated page region with a bottom-left origin. Null renders the whole page.</summary>
    public DjVuRectangle? Region { get; set; }
    /// <summary>Apply the page's declared display rotation.</summary>
    public bool ApplyRotation { get; set; } = true;
    /// <summary>Output device gamma; the conventional display value is 2.2.</summary>
    public double Gamma { get; set; } = 2.2;
    /// <summary>Background for a bitonal page without a background layer.</summary>
    public OfficeColor Background { get; set; } = OfficeColor.White;
    /// <summary>Sampling used when changing the composed page's resolution.</summary>
    public OfficeRasterResamplingMode Resampling { get; set; } = OfficeRasterResamplingMode.Area;
    /// <summary>Maximum pixels in the returned image.</summary>
    public long MaxPixels { get; set; } = 32L * 1024 * 1024;
    /// <summary>Maximum retained codec and raster working bytes in this operation, also capped by read options.</summary>
    public long MaxBytes { get; set; } = 256L * 1024 * 1024;
    /// <summary>Maximum aggregate bitmap samples inspected while painting clipped mask placements, including overlap.</summary>
    public long MaxMaskPaintSamples { get; set; } = 128L * 1024 * 1024;
    /// <summary>
    /// Maximum time for one render. Exceeding it throws <see cref="OfficeImageExportTimeoutException"/>, which callers
    /// can tell apart from their own cancellation. Default: <see cref="System.Threading.Timeout.InfiniteTimeSpan"/>.
    /// </summary>
    public TimeSpan RenderTimeout { get; set; } = System.Threading.Timeout.InfiniteTimeSpan;

    /// <summary>Creates an independent, validated settings snapshot.</summary>
    public DjVuRenderOptions Clone() => Snapshot();

    // A pure copy for owners that clone without validating; Snapshot adds the checks.
    internal DjVuRenderOptions Copy() => (DjVuRenderOptions)MemberwiseClone();

    internal DjVuRenderOptions Snapshot() {
        var copy = Copy();
        if (copy.Dpi.HasValue && (copy.Dpi.Value < 1 || copy.Dpi.Value > 6000)) throw new ArgumentOutOfRangeException(nameof(Dpi));
        if (copy.Gamma < 0.3 || copy.Gamma > 5 || double.IsNaN(copy.Gamma)) throw new ArgumentOutOfRangeException(nameof(Gamma));
        if (copy.MaxPixels <= 0 || copy.MaxPixels > 50_000_000) throw new ArgumentOutOfRangeException(nameof(MaxPixels));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxBytes, nameof(MaxBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(copy.MaxMaskPaintSamples, nameof(MaxMaskPaintSamples));
        if (copy.RenderTimeout != System.Threading.Timeout.InfiniteTimeSpan &&
            (copy.RenderTimeout <= TimeSpan.Zero || copy.RenderTimeout.TotalMilliseconds > int.MaxValue))
            throw new ArgumentOutOfRangeException(nameof(RenderTimeout), "RenderTimeout must be positive and at most Int32.MaxValue milliseconds, or Timeout.InfiniteTimeSpan.");
        if (!Enum.IsDefined(typeof(OfficeRasterResamplingMode), copy.Resampling)) throw new ArgumentOutOfRangeException(nameof(Resampling));
        if (copy.Background.A != 255) throw new ArgumentException("DjVu page rendering requires an opaque background.", nameof(Background));
        return copy;
    }
}

/// <summary>A complete selected-page raster and the geometry used to produce it.</summary>
public sealed class DjVuRenderResult : OfficeConversionReport {
    internal DjVuRenderResult(OfficeRasterImage image, int dpi, DjVuRectangle sourceRegion, int rotation, List<OfficeDiagnostic> diagnostics) {
        Image = image; Dpi = dpi; SourceRegion = sourceRegion; Rotation = rotation; FidelityDiagnostics = diagnostics.AsReadOnly();
    }
    /// <summary>Owned top-to-bottom RGBA raster. Caller pixel edits do not affect the source document.</summary>
    public OfficeRasterImage Image { get; }
    /// <summary>Requested output resolution.</summary>
    public int Dpi { get; }
    /// <summary>Selected region in unrotated native page pixels.</summary>
    public DjVuRectangle SourceRegion { get; }
    /// <summary>Clockwise rotation applied to the output raster.</summary>
    public int Rotation { get; }
    /// <summary>Explicit preservation qualifications, including non-painted annotations.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }
    /// <inheritdoc />
    public override bool HasLoss => FidelityDiagnostics.Any(d => d.LossKind != OfficeConversionLossKind.None);
    /// <inheritdoc />
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("DjVu rendering reported fidelity loss. Inspect Diagnostics.", this);
}
