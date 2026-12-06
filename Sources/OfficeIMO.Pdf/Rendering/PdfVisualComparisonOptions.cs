using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Pixel alignment used when compared pages have different rendered dimensions.</summary>
public enum PdfVisualPageAlignment {
    /// <summary>Aligns page images at their top-left corners.</summary>
    TopLeft,
    /// <summary>Centers each page image in the comparison canvas.</summary>
    Center
}

/// <summary>Pixel rectangle excluded from visual comparison.</summary>
public readonly struct PdfPixelRegion {
    /// <summary>Creates an ignored pixel rectangle.</summary>
    public PdfPixelRegion(int x, int y, int width, int height) {
        Guard.NonNegative(x, nameof(x));
        Guard.NonNegative(y, nameof(y));
        Guard.PositiveInteger(width, nameof(width));
        Guard.PositiveInteger(height, nameof(height));
        X = x; Y = y; Width = width; Height = height;
    }

    /// <summary>Left pixel.</summary>
    public int X { get; }
    /// <summary>Top pixel.</summary>
    public int Y { get; }
    /// <summary>Region width.</summary>
    public int Width { get; }
    /// <summary>Region height.</summary>
    public int Height { get; }
    internal bool Contains(int x, int y) => x >= X && y >= Y && x < X + Width && y < Y + Height;
}

/// <summary>Options for dependency-free rendered PDF comparison.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfVisualComparisonOptions {
    private readonly List<PdfPixelRegion> _ignoredRegions = new();
    /// <summary>Render scale.</summary>
    public double Scale { get; set; } = 1D;
    /// <summary>Maximum per-channel difference treated as equal, from 0 through 255.</summary>
    public byte ChannelTolerance { get; set; }
    /// <summary>Maximum changed-pixel ratio accepted as equal, from 0 through 1.</summary>
    public double AllowedDifferenceRatio { get; set; }
    /// <summary>Alignment for pages with differing dimensions.</summary>
    public PdfVisualPageAlignment Alignment { get; set; } = PdfVisualPageAlignment.TopLeft;
    /// <summary>Raster background used for both inputs.</summary>
    public OfficeColor Background { get; set; } = OfficeColor.White;
    /// <summary>Ignored comparison regions in output pixel coordinates. At most 4096 regions are accepted.</summary>
    public IList<PdfPixelRegion> IgnoredRegions => _ignoredRegions;
    /// <summary>Optional ordered, document-relative expected-page selection. Null selects every expected page.</summary>
    /// <remarks>When either side is selected, the two selected sequences are paired by position. Extra selected pages are unmatched; no semantic alignment is inferred.</remarks>
    public OfficePageSelector? ExpectedPages { get; set; }
    /// <summary>Optional ordered, document-relative actual-page selection. Null selects every actual page.</summary>
    public OfficePageSelector? ActualPages { get; set; }
    /// <summary>Maximum selected pages on either side, including repeated pages.</summary>
    public int MaxPages { get; set; } = 100;
    /// <summary>Maximum raster pixels allocated for one expected, actual, or diff page image.</summary>
    public long MaxPixelsPerImage { get; set; } = 20_000_000L;
    /// <summary>Maximum aggregate raster pixels allocated across the comparison.</summary>
    public long MaxTotalPixels { get; set; } = 100_000_000L;
    /// <summary>Maximum aggregate PNG bytes retained in the comparison report.</summary>
    public long MaxTotalOutputBytes { get; set; } = 256L * 1024L * 1024L;
    /// <summary>
    /// When true, a pixel above <see cref="ChannelTolerance"/> does not count as changed if it looks like an edge that moved
    /// by less than a pixel: each image's colour lies, within the tolerance, inside the colour range of the other image's 3x3
    /// neighbourhood. Renderers that place the same glyph edges slightly differently then match, while ink added or removed
    /// against plain background still counts. The highlighted diff marks ignored pixels in yellow. Pages with different
    /// dimensions are compared without this rule.
    /// </summary>
    public bool IgnoreAntialiasing { get; set; }

    internal void Validate() {
        if (Scale <= 0D || double.IsNaN(Scale) || double.IsInfinity(Scale)) throw new ArgumentOutOfRangeException(nameof(Scale));
        if (AllowedDifferenceRatio < 0D || AllowedDifferenceRatio > 1D || double.IsNaN(AllowedDifferenceRatio)) throw new ArgumentOutOfRangeException(nameof(AllowedDifferenceRatio));
        if (Alignment < PdfVisualPageAlignment.TopLeft || Alignment > PdfVisualPageAlignment.Center) throw new ArgumentOutOfRangeException(nameof(Alignment));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPages);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPixelsPerImage);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTotalPixels);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTotalOutputBytes);
        if (IgnoredRegions.Count > 4096) {
            throw PdfReadLimitException.Create(PdfReadLimitKind.UnderstandingArtifacts, 4096, IgnoredRegions.Count);
        }
    }

    internal static void EnsureIgnoredRegionWork(int regionCount, long renderedPixels) {
        const long maximumWork = 200_000_000L;
        long work = checked((long)regionCount * renderedPixels);
        if (work > maximumWork) {
            throw PdfReadLimitException.Create(PdfReadLimitKind.UnderstandingArtifacts, maximumWork, work);
        }
    }
}
