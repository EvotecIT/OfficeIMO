namespace OfficeIMO.Drawing;

/// <summary>Controls managed AVIF encoding of still images.</summary>
/// <remarks>
/// Color is stored as lossy 8-bit YUV 4:2:0 unless <see cref="Lossless"/> is set; gray images are stored without color planes. Images with
/// transparency get a separate alpha image, at a higher quality or exact with <see cref="Lossless"/>. AVIF has no physical resolution, so <see cref="OfficeImageEncodeOptions.DpiX"/> and
/// <see cref="OfficeImageEncodeOptions.DpiY"/> are not written.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeAvifEncodeOptions : OfficeImageEncodeOptions {
    /// <inheritdoc />
    public override OfficeImageExportFormat Format => OfficeImageExportFormat.Avif;

    /// <summary>Quality from 1 through 100. The default is 80.</summary>
    /// <remarks>Photos look about the same as JPEG photos of the same quality, in roughly half the bytes. Quality 100 is still lossy; set <see cref="Lossless"/> for exact samples.</remarks>
    public int Quality { get; set; } = 80;

    /// <summary>Whether every sample is stored exactly, transparency included. The default is false.</summary>
    /// <remarks>
    /// <see cref="Quality"/> is ignored then, while <see cref="Effort"/> still applies. Color is stored as full-range RGB 4:4:4, for up to
    /// 16 million pixels. WebP makes the same choice with <see cref="OfficeWebpEncodeOptions.Mode"/>, where lossless is the default.
    /// </remarks>
    public bool Lossless { get; set; }

    /// <summary>How long to search for a smaller file at the same quality. Balanced is the default.</summary>
    public OfficeImageEncodingEffort Effort { get; set; } = OfficeImageEncodingEffort.Balanced;
}
