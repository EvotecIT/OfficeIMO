namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-free RGBA raster image buffer.
/// </summary>
/// <remarks>Pixels use tightly packed, top-to-bottom, straight-alpha RGBA bytes. The mutable image is not thread-safe.
/// Pixel writes outside the canvas are clipped; pixel reads require in-bounds coordinates.</remarks>
public sealed class OfficeRasterImage {
    private readonly byte[] _pixels;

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

    /// <summary>Source format, frame, loss, and orientation evidence when the image came from <see cref="OfficeRasterImageDecoder"/>; otherwise null.</summary>
    /// <remarks>Copies made with <see cref="Clone"/> do not carry it.</remarks>
    public OfficeRasterDecodeInfo? DecodeInfo { get; internal set; }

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

    /// <summary>Returns an independent image with the same dimensions and RGBA samples.</summary>
    public OfficeRasterImage Clone() => FromRgba32(Width, Height, _pixels);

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

    /// <summary>Gets the color of a pixel.</summary>
    public OfficeColor GetPixel(int x, int y) {
        ValidateCoordinates(x, y);
        int offset = ((y * Width) + x) * 4;
        return OfficeColor.FromRgba(_pixels[offset], _pixels[offset + 1], _pixels[offset + 2], _pixels[offset + 3]);
    }

    /// <summary>Sets a pixel without alpha blending. Coordinates outside the canvas are ignored.</summary>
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

    /// <summary>Fills the whole image with a color.</summary>
    public void Fill(OfficeColor color) {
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
