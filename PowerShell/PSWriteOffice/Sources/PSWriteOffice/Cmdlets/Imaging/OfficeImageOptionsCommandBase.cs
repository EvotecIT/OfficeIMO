using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Imaging;

/// <summary>Shared PowerShell-native parameters for OfficeIMO image export option builders.</summary>
public abstract class OfficeImageOptionsCommandBase<TOptions> : OfficeCmdlet where TOptions : OfficeImageExportOptions {
    /// <summary>Maximum output width in pixels.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public virtual int? MaxOutputWidth { get; set; }
    /// <summary>Maximum output height in pixels.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxOutputHeight { get; set; }
    /// <summary>Maximum pixels allocated for one raster image.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxRasterPixelCount { get; set; }
    /// <summary>Reduce or reject oversized raster output.</summary>
    [Parameter] public OfficeRasterOverflowBehavior? RasterOverflowBehavior { get; set; }
    /// <summary>Maximum images accepted from one batch export.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxOutputCount { get; set; }
    /// <summary>Maximum aggregate raster pixels accepted from one batch.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxTotalRasterPixelCount { get; set; }
    /// <summary>Maximum aggregate encoded bytes accepted from one batch.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long? MaxTotalEncodedBytes { get; set; }
    /// <summary>Maximum seconds allowed for one render.</summary>
    [Parameter] [ValidateRange(double.Epsilon, 2147483d)] public double? RenderTimeoutSeconds { get; set; }
    /// <summary>Maximum independent renders processed concurrently.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int? MaxDegreeOfParallelism { get; set; }
    /// <summary>BCP 47 language hint for text shaping.</summary>
    [Parameter] public string? TextShapingLanguage { get; set; }
    /// <summary>Report (default) returns content that cannot be drawn exactly as diagnostics; Fail rejects the export instead.</summary>
    [Parameter] public OfficeLossPolicy? LossPolicy { get; set; }

    /// <summary>Applies shared settings to a format-specific option object.</summary>
    protected void ApplyCommon(TOptions options) {
        if (MaxOutputWidth.HasValue) options.MaxOutputWidth = MaxOutputWidth.Value;
        if (MaxOutputHeight.HasValue) options.MaxOutputHeight = MaxOutputHeight.Value;
        if (MaxRasterPixelCount.HasValue) options.MaxRasterPixels = MaxRasterPixelCount.Value;
        if (RasterOverflowBehavior.HasValue) options.RasterOverflowBehavior = RasterOverflowBehavior.Value;
        if (MaxOutputCount.HasValue) options.MaxOutputs = MaxOutputCount.Value;
        if (MaxTotalRasterPixelCount.HasValue) options.MaxTotalRasterPixels = MaxTotalRasterPixelCount.Value;
        if (MaxTotalEncodedBytes.HasValue) options.MaxOutputBytes = MaxTotalEncodedBytes.Value;
        if (RenderTimeoutSeconds.HasValue) options.RenderTimeout = TimeSpan.FromSeconds(RenderTimeoutSeconds.Value);
        if (MaxDegreeOfParallelism.HasValue) options.MaxDegreeOfParallelism = MaxDegreeOfParallelism.Value;
        if (TextShapingLanguage != null) options.TextShapingLanguage = TextShapingLanguage;
        if (LossPolicy.HasValue) options.LossPolicy = LossPolicy.Value;
    }

    /// <summary>Returns whether PowerShell bound a parameter, including an explicitly false switch.</summary>
    protected bool IsBound(string name) => MyInvocation.BoundParameters.ContainsKey(name);
}
