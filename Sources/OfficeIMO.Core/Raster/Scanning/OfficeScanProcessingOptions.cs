namespace OfficeIMO.Drawing;

/// <summary>Output color treatment for an explicitly requested scan-cleanup operation.</summary>
public enum OfficeScanColorMode {
    /// <summary>Retains color while applying the selected geometric and background corrections.</summary>
    PreserveColor,
    /// <summary>Produces opaque grayscale samples.</summary>
    Grayscale,
    /// <summary>Produces opaque black or white samples using a measured or explicit threshold.</summary>
    Bilevel
}

/// <summary>Bounded, opt-in scan cleanup. The supplied source image is never modified.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeScanProcessingOptions {
    /// <summary>Explicit clockwise quarter-turns, applied before deskew. Must be zero through three.</summary>
    public int ClockwiseQuarterTurns { get; set; }
    /// <summary>Additional clockwise rotation, from minus fifteen through fifteen degrees, applied with any detected deskew correction.</summary>
    public double StraightenDegrees { get; set; }
    /// <summary>Input sample mapped to black, from zero through 254. Must be less than WhitePoint.</summary>
    public int BlackPoint { get; set; }
    /// <summary>Input sample mapped to white, from one through 255. Must exceed BlackPoint.</summary>
    public int WhitePoint { get; set; } = 255;
    /// <summary>Midtone gamma, from 0.1 through 10. Values above one lighten midtones.</summary>
    public double Gamma { get; set; } = 1D;
    /// <summary>Detects a small text-line skew and corrects it only when the confidence threshold is met.</summary>
    public bool Deskew { get; set; } = true;
    /// <summary>Skew is corrected below this angle, from one through fifteen degrees. A larger one is only reported.</summary>
    public double MaximumDeskewAngleDegrees { get; set; } = 15D;
    /// <summary>How clearly the characters must line up at the detected angle, from zero through one, before the skew is corrected.</summary>
    public double MinimumDeskewConfidence { get; set; } = 0.08D;
    /// <summary>Normalizes locally estimated paper brightness while retaining darker foreground samples.</summary>
    public bool NormalizeBackground { get; set; } = true;
    /// <summary>Radius, in processed pixels, of the local paper-brightness window. Must be one through 128.</summary>
    public int BackgroundRadius { get; set; } = 15;
    /// <summary>Color conversion applied after geometry and background normalization.</summary>
    public OfficeScanColorMode ColorMode { get; set; } = OfficeScanColorMode.Grayscale;
    /// <summary>Optional bilevel threshold. Null selects a global histogram threshold; values are one through 254.</summary>
    public int? BilevelThreshold { get; set; }
    /// <summary>Optional longest-side limit. Images are downsampled proportionally and are never enlarged.</summary>
    public int? MaxDimension { get; set; }
    /// <summary>Maximum pixels in the source or any output canvas.</summary>
    public long MaxPixels { get; set; } = 20_000_000L;
    /// <summary>Maximum accounted managed bytes, including source, output, analysis, and resampling buffers.</summary>
    public long MaxWorkingBytes { get; set; } = 256L * 1024L * 1024L;
    /// <summary>Maximum sampled foreground points used by deskew analysis.</summary>
    public int MaxAnalysisSamples { get; set; } = 32_000;
    /// <summary>Maximum point projections evaluated during deskew analysis.</summary>
    public long MaxAnalysisOperations { get; set; } = 10_000_000L;

    /// <summary>Creates an independent snapshot.</summary>
    public OfficeScanProcessingOptions Clone() => (OfficeScanProcessingOptions)MemberwiseClone();

    /// <summary>Validates operation settings before allocating buffers or requesting provider work.</summary>
    public void Validate() {
        ArgumentOutOfRangeException.ThrowIfNegative(ClockwiseQuarterTurns);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(ClockwiseQuarterTurns, 3);
        if (!Finite(StraightenDegrees) || Math.Abs(StraightenDegrees) > 15D) throw new ArgumentOutOfRangeException(nameof(StraightenDegrees));
        ArgumentOutOfRangeException.ThrowIfNegative(BlackPoint);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(BlackPoint, 254);
        if (WhitePoint <= BlackPoint || WhitePoint > 255) throw new ArgumentOutOfRangeException(nameof(WhitePoint));
        if (!Finite(Gamma) || Gamma < 0.1D || Gamma > 10D) throw new ArgumentOutOfRangeException(nameof(Gamma));
        if (!Finite(MaximumDeskewAngleDegrees) || MaximumDeskewAngleDegrees < 1D || MaximumDeskewAngleDegrees > 15D)
            throw new ArgumentOutOfRangeException(nameof(MaximumDeskewAngleDegrees));
        if (!Finite(MinimumDeskewConfidence) || MinimumDeskewConfidence < 0D || MinimumDeskewConfidence > 1D)
            throw new ArgumentOutOfRangeException(nameof(MinimumDeskewConfidence));
        if (BackgroundRadius < 1 || BackgroundRadius > 128) throw new ArgumentOutOfRangeException(nameof(BackgroundRadius));
        if (ColorMode < OfficeScanColorMode.PreserveColor || ColorMode > OfficeScanColorMode.Bilevel) throw new ArgumentOutOfRangeException(nameof(ColorMode));
        if (BilevelThreshold.HasValue && (BilevelThreshold < 1 || BilevelThreshold > 254)) throw new ArgumentOutOfRangeException(nameof(BilevelThreshold));
        if (MaxDimension.HasValue && MaxDimension <= 0) throw new ArgumentOutOfRangeException(nameof(MaxDimension));
        if (MaxPixels <= 0 || MaxPixels > OfficeRasterGuards.MaxPixels) throw new ArgumentOutOfRangeException(nameof(MaxPixels));
        if (MaxWorkingBytes <= 0 || MaxWorkingBytes > OfficeRasterGuards.MaxDecodedBytes) throw new ArgumentOutOfRangeException(nameof(MaxWorkingBytes));
        if (MaxAnalysisSamples < 1 || MaxAnalysisSamples > 1_000_000) throw new ArgumentOutOfRangeException(nameof(MaxAnalysisSamples));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAnalysisOperations);
    }

    private static bool Finite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}