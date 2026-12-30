namespace OfficeIMO.Rtf;

/// <summary>
/// RTF picture payload preserved without external imaging dependencies.
/// </summary>
public sealed partial class RtfImage : IRtfBlock, IRtfInline {
    private byte[]? _data;
    private RtfPayloadSource? _deferredPayload;
    /// <summary>Creates a picture from bytes already in the given format.</summary>
    public RtfImage(OfficeImageFormat format, byte[] data) {
        Format = format;
        Data = data ?? Array.Empty<byte>();
    }
    internal RtfImage(OfficeImageFormat format, RtfPayloadSource source) { Format = format; _deferredPayload = source; }

    /// <summary>Image format: <see cref="OfficeImageFormat.Png"/>, <see cref="OfficeImageFormat.Jpeg"/>,
    /// <see cref="OfficeImageFormat.Dib"/>, <see cref="OfficeImageFormat.Wmf"/>, <see cref="OfficeImageFormat.Emf"/>, or
    /// <see cref="OfficeImageFormat.Unknown"/> for a picture type RTF readers may not recognize.</summary>
    public OfficeImageFormat Format { get; set; }

    /// <summary>Whether a tracked change deleted the picture when it was read.</summary>
    internal bool IsDeleted { get; set; }

    /// <summary>Returns a copy of the encoded image bytes.</summary>
    public byte[] ToBytes() => (byte[])Data.Clone();

    /// <summary>Opens a read-only stream over the encoded image bytes.</summary>
    public Stream OpenRead() => new MemoryStream(Data, writable: false);

    /// <summary>Replaces the picture's image in place. The desired size, scale, crop, layout and alternative text stay as they are;
    /// <see cref="SourceWidth"/> and <see cref="SourceHeight"/> described the old image and are cleared.</summary>
    /// <param name="imageBytes">The new encoded image. A BMP is stored as the DIB that RTF uses.</param>
    /// <param name="format">The image format, or null to detect it from the bytes.</param>
    /// <returns>The same picture.</returns>
    public RtfImage ReplaceImage(byte[] imageBytes, OfficeImageFormat? format = null) {
        ArgumentNullException.ThrowIfNull(imageBytes);
        (Format, Data) = Normalize((byte[])imageBytes.Clone(), format);
        SourceWidth = SourceHeight = null;
        return this;
    }

    internal byte[] Data {
        get { if (_data == null) { _data = _deferredPayload!.ReadBytes(); _deferredPayload = null; } return _data; }
        set { _data = value; _deferredPayload = null; }
    }
    /// <summary>Available decoded byte length without materializing a deferred source payload.</summary>
    public long Length => _data?.LongLength ?? _deferredPayload!.ActualLength;

    /// <summary>Original width in pixels, or in hundredths of a millimeter for a metafile, when present.</summary>
    public int? SourceWidth { get; set; }

    /// <summary>Original height in pixels, or in hundredths of a millimeter for a metafile, when present.</summary>
    public int? SourceHeight { get; set; }

    /// <summary>Desired width when present.</summary>
    public OfficeLength? DesiredWidth { get; set; }

    /// <summary>Desired height when present.</summary>
    public OfficeLength? DesiredHeight { get; set; }

    /// <summary>Horizontal picture scale as a percentage. An omitted value means 100.</summary>
    public int? ScaleXPercent { get; set; }

    /// <summary>Vertical picture scale as a percentage. An omitted value means 100.</summary>
    public int? ScaleYPercent { get; set; }

    /// <summary>Unscaled twips cropped from the left edge. Negative values add space.</summary>
    public OfficeLength? CropLeft { get; set; }

    /// <summary>Unscaled twips cropped from the top edge. Negative values add space.</summary>
    public OfficeLength? CropTop { get; set; }

    /// <summary>Unscaled twips cropped from the right edge. Negative values add space.</summary>
    public OfficeLength? CropRight { get; set; }

    /// <summary>Unscaled twips cropped from the bottom edge. Negative values add space.</summary>
    public OfficeLength? CropBottom { get; set; }

    /// <summary>Alternative text or description.</summary>
    public string? AltText { get; set; }

    /// <summary>Creates a picture from encoded image bytes, detecting the format unless the options name it.</summary>
    internal static RtfImage Create(byte[] bytes, OfficeLength? width, OfficeLength? height, RtfImageOptions? options) {
        ArgumentNullException.ThrowIfNull(bytes);
        (OfficeImageFormat format, bytes) = Normalize(bytes, options?.Format);
        return new RtfImage(format, bytes) { DesiredWidth = width, DesiredHeight = height, AltText = options?.AltText };
    }

    private static (OfficeImageFormat Format, byte[] Bytes) Normalize(byte[] bytes, OfficeImageFormat? requested) {
        OfficeImageFormat format = requested ?? Detect(bytes);
        if (format == OfficeImageFormat.Bmp) {
            bytes = ToDib(bytes);
            format = OfficeImageFormat.Dib;
        }
        if (format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Dib or OfficeImageFormat.Wmf or OfficeImageFormat.Emf or OfficeImageFormat.Unknown)) {
            throw new NotSupportedException("RTF stores PNG, JPEG, BMP (as DIB), WMF and EMF pictures, not " + format + ".");
        }
        return (format, bytes);
    }

    internal static byte[] ReadAll(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return File.ReadAllBytes(path);
    }

    internal static byte[] ReadAll(Stream stream) {
        ArgumentNullException.ThrowIfNull(stream);
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    private static OfficeImageFormat Detect(byte[] bytes) {
        if (OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo info)) return info.Format;
        throw new NotSupportedException("The picture format could not be detected. Set RtfImageOptions.Format.");
    }

    // A BMP file is a 14-byte file header followed by the device-independent bitmap RTF stores.
    private static byte[] ToDib(byte[] bmp) {
        const int FileHeaderLength = 14;
        if (bmp.Length <= FileHeaderLength || bmp[0] != (byte)'B' || bmp[1] != (byte)'M') return bmp;
        var dib = new byte[bmp.Length - FileHeaderLength];
        Buffer.BlockCopy(bmp, FileHeaderLength, dib, 0, dib.Length);
        return dib;
    }
}
