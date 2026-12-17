namespace OfficeIMO.Drawing;

/// <summary>PNG encoding options.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficePngEncodeOptions : OfficeImageEncodeOptions {
    /// <inheritdoc />
    public override OfficeImageExportFormat Format => OfficeImageExportFormat.Png;

    /// <summary>Lossless encoding effort. Balanced is the default; Smallest opts into candidate searches.</summary>
    /// <remarks>Applies when Compression is Optimal.</remarks>
    public OfficeImageEncodingEffort Effort { get; set; } = OfficeImageEncodingEffort.Balanced;

    // An RGB ICC profile requires RGB/RGBA or indexed samples, even for gray pixels.
    internal bool RequireRgbColorSpace { get; set; }
    internal bool RequireGrayColorSpace { get; set; }
    /// <summary>Zlib compression strategy.</summary>
    public OfficePngCompression Compression { get; set; } = OfficePngCompression.Optimal;

    /// <summary>Writes the PNG pHYs resolution chunk.</summary>
    public bool WritePhysicalResolution { get; set; } = true;
}
