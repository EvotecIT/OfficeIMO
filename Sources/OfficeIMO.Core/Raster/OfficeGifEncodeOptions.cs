namespace OfficeIMO.Drawing;

/// <summary>Controls managed GIF encoding of still images and animations.</summary>
/// <remarks>
/// GIF stores at most 256 colors per frame, and each pixel is either opaque or fully transparent: pixels with alpha below 128 become
/// transparent, all others opaque. Colors are kept exactly when they fit the palette. Otherwise each frame gets its own palette.
/// GIF has no physical resolution, so <see cref="OfficeImageEncodeOptions.DpiX"/> and <see cref="OfficeImageEncodeOptions.DpiY"/> are not written.
/// Frame timing and the play count come from <see cref="OfficeRasterFrames"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeGifEncodeOptions : OfficeImageEncodeOptions {
    /// <inheritdoc />
    public override OfficeImageExportFormat Format => OfficeImageExportFormat.Gif;

    /// <summary>Largest palette per frame, from 2 through 256. The default is 256.</summary>
    /// <remarks>Images with transparency and animations use one of these entries for transparent pixels.</remarks>
    public int MaxColors { get; set; } = 256;

    /// <summary>Whether to spread the color error of reduced palettes over neighboring pixels. The default is true.</summary>
    /// <remarks>Dithering hides banding in photos and gradients and makes the file larger. It has no effect when all colors fit the palette.</remarks>
    public bool Dither { get; set; } = true;
}
