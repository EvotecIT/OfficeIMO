namespace OfficeIMO.Drawing;

/// <summary>Settings for one raster output format.</summary>
/// <remarks>
/// <see cref="OfficePngEncodeOptions"/>, <see cref="OfficeJpegEncodeOptions"/>, <see cref="OfficeTiffEncodeOptions"/>,
/// <see cref="OfficeWebpEncodeOptions"/>, <see cref="OfficeGifEncodeOptions"/> and <see cref="OfficeAvifEncodeOptions"/> derive from this class and are reached through <see cref="OfficeRasterEncodingOptions"/>.
/// Settings shared by every format, such as the output limit and metadata, live on <see cref="OfficeRasterEncodingOptions"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public abstract class OfficeImageEncodeOptions {
    private protected OfficeImageEncodeOptions() {
    }

    /// <summary>Output format these settings apply to.</summary>
    public abstract OfficeImageExportFormat Format { get; }

    /// <summary>Horizontal resolution in dots per inch written to the format's resolution field.</summary>
    public double DpiX { get; set; } = 96D;

    /// <summary>Vertical resolution in dots per inch written to the format's resolution field.</summary>
    public double DpiY { get; set; } = 96D;

    /// <summary>ICC profile the encoder writes with the pixels. <see cref="OfficeRasterEncodingOptions"/> hands it over for each file.</summary>
    internal byte[]? ColorProfile { get; set; }
}
