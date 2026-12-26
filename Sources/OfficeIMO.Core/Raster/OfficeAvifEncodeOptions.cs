namespace OfficeIMO.Drawing;

/// <summary>Controls managed AVIF encoding of still images.</summary>
/// <remarks>
/// Color is stored as 8-bit YUV 4:2:0 and is always lossy; gray images are stored without color planes. Images with transparency get a
/// separate alpha image at a higher quality. AVIF has no physical resolution, so <see cref="OfficeImageEncodeOptions.DpiX"/> and
/// <see cref="OfficeImageEncodeOptions.DpiY"/> are not written.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeAvifEncodeOptions : OfficeImageEncodeOptions {
    /// <inheritdoc />
    public override OfficeImageExportFormat Format => OfficeImageExportFormat.Avif;

    /// <summary>Quality from 1 through 100. The default is 80.</summary>
    /// <remarks>Photos look about the same as JPEG photos of the same quality, in roughly half the bytes. Quality 100 is still lossy.</remarks>
    public int Quality { get; set; } = 80;

    /// <summary>How long to search for a smaller file at the same quality. Balanced is the default.</summary>
    public OfficeImageEncodingEffort Effort { get; set; } = OfficeImageEncodingEffort.Balanced;
}
