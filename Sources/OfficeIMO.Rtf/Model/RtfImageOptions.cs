namespace OfficeIMO.Rtf;

/// <summary>Settings for a picture added with <c>AddImage</c>.</summary>
public sealed class RtfImageOptions {
    /// <summary>Alternative text that describes the picture, or null for none.</summary>
    public string? AltText { get; set; }

    /// <summary>
    /// The picture format, or null (the default) to detect it from the bytes. RTF stores PNG, JPEG, DIB, WMF and EMF pictures;
    /// a BMP file is stored as a DIB.
    /// </summary>
    public OfficeImageFormat? Format { get; set; }
}
