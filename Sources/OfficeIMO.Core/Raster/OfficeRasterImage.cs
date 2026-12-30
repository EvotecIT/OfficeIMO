namespace OfficeIMO.Drawing;

/// <summary>
/// A raster image: load it, process it and save it in one place.
/// </summary>
/// <remarks>
/// <para>Load with <see cref="Load(string, OfficeRasterDecodeOptions, CancellationToken)"/> (or a stream or bytes),
/// process with <see cref="Resize(int, int, OfficeRasterResizeOptions, CancellationToken)"/>, <see cref="Crop"/>, <see cref="Rotate"/>,
/// <see cref="Flip"/>, <see cref="AutoOrient"/> and <see cref="Apply"/>, and write with
/// <see cref="Save(string, OfficeRasterEncodingOptions, CancellationToken)"/> or <see cref="ToBytes"/>. Use
/// <see cref="OfficeRasterFrames"/> for every frame of an animation or every page of a multi-page file.</para>
/// <para>Processing methods return a new image and leave this one unchanged. Drawing methods (<see cref="SetPixel"/>,
/// <see cref="BlendPixel"/>, <see cref="Fill"/>, <see cref="DrawText(string, double, double, double, double, OfficeColor, OfficeRasterTextOptions, CancellationToken)"/>) and
/// <see cref="GetPixelRow"/> change this image.</para>
/// <para>Pixels are stored in <see cref="PixelFormat"/>: tightly packed, top-to-bottom, straight-alpha RGBA bytes. The image is not thread-safe.
/// Pixel writes outside the canvas are clipped; pixel reads require in-bounds coordinates.</para>
/// </remarks>
public sealed partial class OfficeRasterImage {
    private byte[] _pixels;

    internal byte[] PixelBuffer => _pixels;

    /// <summary>
    /// Creates a new RGBA image buffer.
    /// </summary>
    public OfficeRasterImage(int width, int height, OfficeColor? background = null) {
        if (width <= 0) {
            throw new ArgumentOutOfRangeException(nameof(width), "Width must be positive.");
        }

        if (height <= 0) {
            throw new ArgumentOutOfRangeException(nameof(height), "Height must be positive.");
        }

        OfficeRasterGuards.EnsureOutputPixels(width, height, "Image dimensions exceed the managed image limit.");
        Width = width;
        Height = height;
        _pixels = new byte[checked(width * height * 4)];
        if (background.HasValue) {
            Fill(background.Value);
        }
    }

    /// <summary>Image width in pixels.</summary>
    public int Width { get; }

    /// <summary>Image height in pixels.</summary>
    public int Height { get; }

    /// <summary>Layout of the stored pixels.</summary>
    /// <remarks>Images are <see cref="OfficePixelFormat.Rgba32"/>. Code that reads rows or copies pixels should check this value.</remarks>
    public OfficePixelFormat PixelFormat => OfficePixelFormat.Rgba32;

    /// <summary>Bytes in one pixel row, with no padding between rows.</summary>
    public int RowLength => Width * 4;

    /// <summary>Source format, frame, loss, and orientation evidence when the image was loaded; otherwise null.</summary>
    /// <remarks>Copies made with <see cref="Clone"/> and the results of processing methods do not carry it.</remarks>
    public OfficeRasterDecodeInfo? DecodeInfo { get; internal set; }

    /// <summary>Bits per channel of the file this picture, or the one it was made from, was read from; zero when unknown.</summary>
    internal int SourceBits { get; set; }

    /// <summary>EXIF, XMP, IPTC and ICC profiles and resolution read from the loaded file, or null.</summary>
    /// <remarks>
    /// Loading fills this when the source carries readable metadata that fits the remaining memory budget. When loading applied the EXIF orientation to the pixels,
    /// the orientation tag is removed here. Processing methods copy it to their result. Saving writes the color profile, and
    /// the rest only when <see cref="OfficeRasterEncodingOptions.Metadata"/> is set, for example to this value. The pixels have the colors of the profile, not sRGB. From AVIF and HEIC
    /// files only the color profile is read.
    /// </remarks>
    public OfficeImageMetadata? Metadata { get; set; }

    /// <summary>Copies every pixel row, in <see cref="PixelFormat"/> layout, into <paramref name="destination"/>.</summary>
    /// <param name="destination">Buffer of at least <see cref="RowLength"/> times <see cref="Height"/> bytes.</param>
    public void CopyPixels(Span<byte> destination) {
        if (destination.Length < _pixels.Length) throw new ArgumentException("The destination is smaller than the image pixels.", nameof(destination));
        _pixels.AsSpan().CopyTo(destination);
    }

    /// <summary>Returns one pixel row, in <see cref="PixelFormat"/> layout, without copying it.</summary>
    /// <remarks>Writing to the returned span changes this image.</remarks>
    /// <param name="y">Zero-based row index.</param>
    public Span<byte> GetPixelRow(int y) {
        if ((uint)y >= (uint)Height) throw new ArgumentOutOfRangeException(nameof(y));
        return _pixels.AsSpan(y * RowLength, RowLength);
    }

    /// <summary>Returns an independent copy of the tightly packed RGBA pixels.</summary>
    /// <remarks>The source and snapshot must fit the managed image working-set limit, as for <see cref="Clone"/>.</remarks>
    public byte[] GetPixels() {
        EnsureSnapshotWorkingSet();
#if NET8_0_OR_GREATER
        byte[] copy = GC.AllocateUninitializedArray<byte>(_pixels.Length);
#else
        byte[] copy = new byte[_pixels.Length];
#endif
        Buffer.BlockCopy(_pixels, 0, copy, 0, _pixels.Length);
        return copy;
    }

    /// <summary>Creates an image from tightly packed, top-to-bottom RGBA bytes, copying the caller's buffer.</summary>
    /// <remarks>The buffer must contain exactly four bytes per pixel. Subsequent caller changes do not affect the image.</remarks>
    public static OfficeRasterImage FromRgba32(int width, int height, byte[] pixels) {
        ValidateRgba32Buffer(width, height, pixels);
        OfficeRasterGuards.EnsureOutputPixels(width, height, "RGBA image dimensions exceed the managed image limit.");
        if (pixels.LongLength * 2L + 64L * 1024L > OfficeRasterGuards.MaxDecodedBytes) {
            throw new ArgumentException("Copying the RGBA image exceeds the managed image working-set limit.", nameof(pixels));
        }
        return new OfficeRasterImage(width, height, (byte[])pixels.Clone());
    }

    /// <summary>Returns an independent image with the same dimensions, RGBA samples and <see cref="Metadata"/>.</summary>
    public OfficeRasterImage Clone() => WithMetadata(FromRgba32(Width, Height, _pixels));

    /// <summary>Creates an image by taking ownership of a newly allocated decoder buffer.</summary>
    internal static OfficeRasterImage FromOwnedRgba32(int width, int height, byte[] pixels) {
        ValidateRgba32Buffer(width, height, pixels);
        return new OfficeRasterImage(width, height, pixels);
    }

    private OfficeRasterImage(int width, int height, byte[] ownedPixels) {
        Width = width;
        Height = height;
        _pixels = ownedPixels;
    }

    /// <summary>Gets the color of a pixel, as stored. In an image with a color profile it is a color of that profile, not of sRGB.</summary>
    public OfficeColor GetPixel(int x, int y) {
        ValidateCoordinates(x, y);
        int offset = ((y * Width) + x) * 4;
        return OfficeColor.FromRgba(_pixels[offset], _pixels[offset + 1], _pixels[offset + 2], _pixels[offset + 3]);
    }

    /// <summary>Sets a pixel without alpha blending. Coordinates outside the canvas are ignored.</summary>
    /// <remarks>The color is stored as it is, the way <see cref="GetPixel"/> reads it. <see cref="FillRectangle"/> takes sRGB colors for images with a color profile.</remarks>
    public void SetPixel(int x, int y, OfficeColor color) {
        if ((uint)x >= (uint)Width || (uint)y >= (uint)Height) {
            return;
        }

        int offset = ((y * Width) + x) * 4;
        _pixels[offset] = color.R;
        _pixels[offset + 1] = color.G;
        _pixels[offset + 2] = color.B;
        _pixels[offset + 3] = color.A;
    }

    /// <summary>Alpha blends a pixel over the current pixel. Coordinates outside the canvas are ignored.</summary>
    /// <remarks>Like <see cref="SetPixel"/>, this takes a color as the image stores it.</remarks>
    public void BlendPixel(int x, int y, OfficeColor color) {
        if ((uint)x >= (uint)Width || (uint)y >= (uint)Height || color.A == 0) {
            return;
        }

        if (color.A == 255) {
            SetPixel(x, y, color);
            return;
        }

        int offset = ((y * Width) + x) * 4;
        double sourceAlpha = color.A / 255D;
        double targetAlpha = _pixels[offset + 3] / 255D;
        double outputAlpha = sourceAlpha + (targetAlpha * (1D - sourceAlpha));
        if (outputAlpha <= 0D) {
            _pixels[offset] = 0;
            _pixels[offset + 1] = 0;
            _pixels[offset + 2] = 0;
            _pixels[offset + 3] = 0;
            return;
        }

        _pixels[offset] = BlendChannel(color.R, _pixels[offset], sourceAlpha, targetAlpha, outputAlpha);
        _pixels[offset + 1] = BlendChannel(color.G, _pixels[offset + 1], sourceAlpha, targetAlpha, outputAlpha);
        _pixels[offset + 2] = BlendChannel(color.B, _pixels[offset + 2], sourceAlpha, targetAlpha, outputAlpha);
        _pixels[offset + 3] = (byte)Math.Round(outputAlpha * 255D);
    }

    /// <summary>Fills the whole image with an sRGB color. A color profile of the old pixels is removed unless the color is black or white.</summary>
    public void Fill(OfficeColor color) {
        if (Metadata?.IccProfileData != null && DependsOnProfile(color)) RemoveProfile();
#if NET8_0_OR_GREATER
        if (_pixels.Length == 0) return;
        _pixels[0] = color.R; _pixels[1] = color.G; _pixels[2] = color.B; _pixels[3] = color.A;
        uint packed = System.Runtime.InteropServices.MemoryMarshal.Read<uint>(_pixels);
        System.Runtime.InteropServices.MemoryMarshal.Cast<byte, uint>(_pixels.AsSpan()).Fill(packed);
#else
        for (int i = 0; i < _pixels.Length; i += 4) {
            _pixels[i] = color.R;
            _pixels[i + 1] = color.G;
            _pixels[i + 2] = color.B;
            _pixels[i + 3] = color.A;
        }
#endif
    }

    private void ValidateCoordinates(int x, int y) {
        if ((uint)x >= (uint)Width) {
            throw new ArgumentOutOfRangeException(nameof(x));
        }

        if ((uint)y >= (uint)Height) {
            throw new ArgumentOutOfRangeException(nameof(y));
        }
    }

    // Whether GetPixels can copy the pixels within the managed working-set limit.
    internal bool CanCopyPixels => _pixels.LongLength * 2L + 64L * 1024L <= OfficeRasterGuards.MaxDecodedBytes;

    private void EnsureSnapshotWorkingSet() {
        if (!CanCopyPixels) {
            throw new ArgumentException("Copying the RGBA image exceeds the managed image working-set limit.");
        }
    }

    private static void ValidateRgba32Buffer(int width, int height, byte[] pixels) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);
        ArgumentNullException.ThrowIfNull(pixels);
        if (pixels.Length != checked(width * height * 4)) {
            throw new ArgumentException("RGBA buffer length does not match image dimensions.", nameof(pixels));
        }
    }

    private static byte BlendChannel(byte source, byte target, double sourceAlpha, double targetAlpha, double outputAlpha) {
        double value = ((source * sourceAlpha) + (target * targetAlpha * (1D - sourceAlpha))) / outputAlpha;
        return (byte)Math.Round(value);
    }
}
