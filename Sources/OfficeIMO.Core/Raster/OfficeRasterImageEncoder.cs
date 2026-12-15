namespace OfficeIMO.Drawing;

/// <summary>
/// Shared dependency-free encoder for raster export formats.
/// </summary>
public static partial class OfficeRasterImageEncoder {
    internal const double PngMinimumDpi = 0.0127D;
    internal const double JpegMinimumDpi = 0.5D;
    internal const double TiffMinimumDpi = 0.001D;
    internal const double WebpMinimumDpi = 0.0001D;
    internal const double PngMaximumDpi = uint.MaxValue * 0.0254D;
    internal const double BmpMaximumDpi = int.MaxValue * 0.0254D;
    internal const double JpegMaximumDpi = ushort.MaxValue;
    internal const double TiffMaximumDpi = 1000000D;
    internal const double WebpMaximumDpi = 1000000D;
    internal const int JpegMaximumDimension = ushort.MaxValue;
    internal const int WebpMaximumDimension = 16384;

    /// <summary>Returns the maximum supported pixel width or height for a raster format.</summary>
    public static int GetMaximumDimension(OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => int.MaxValue,
        OfficeImageExportFormat.Jpeg => JpegMaximumDimension,
        OfficeImageExportFormat.Tiff => int.MaxValue,
        OfficeImageExportFormat.Webp => WebpMaximumDimension,
        OfficeImageExportFormat.Bmp or OfficeImageExportFormat.Pbm => int.MaxValue,
        OfficeImageExportFormat.Tga => ushort.MaxValue,
        OfficeImageExportFormat.Icon => 256,
        OfficeImageExportFormat.Svg => throw new ArgumentException("SVG output does not have a raster dimension limit.", nameof(format)),
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

    /// <summary>Returns the maximum source pixel count accepted by a raster encoder.</summary>
    public static long GetMaximumPixelCount(OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => long.MaxValue,
        OfficeImageExportFormat.Jpeg => OfficeRasterGuards.MaxEncodedBytes / 4L,
        OfficeImageExportFormat.Tiff => long.MaxValue,
        OfficeImageExportFormat.Webp => long.MaxValue,
        OfficeImageExportFormat.Bmp or OfficeImageExportFormat.Pbm or OfficeImageExportFormat.Tga or OfficeImageExportFormat.Icon => OfficeRasterGuards.MaxPixels,
        OfficeImageExportFormat.Svg => throw new ArgumentException("SVG output does not have a raster pixel limit.", nameof(format)),
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

    internal static double GetMinimumDpi(OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => PngMinimumDpi,
        OfficeImageExportFormat.Jpeg => JpegMinimumDpi,
        OfficeImageExportFormat.Tiff => TiffMinimumDpi,
        OfficeImageExportFormat.Webp => WebpMinimumDpi,
        OfficeImageExportFormat.Bmp or OfficeImageExportFormat.Pbm or OfficeImageExportFormat.Tga or OfficeImageExportFormat.Icon => PngMinimumDpi,
        OfficeImageExportFormat.Svg => throw new ArgumentException("SVG output does not encode raster density.", nameof(format)),
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

    internal static double GetMaximumDpi(OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => PngMaximumDpi,
        OfficeImageExportFormat.Jpeg => JpegMaximumDpi,
        OfficeImageExportFormat.Tiff => TiffMaximumDpi,
        OfficeImageExportFormat.Webp => WebpMaximumDpi,
        OfficeImageExportFormat.Bmp => BmpMaximumDpi,
        OfficeImageExportFormat.Pbm or OfficeImageExportFormat.Tga or OfficeImageExportFormat.Icon => PngMaximumDpi,
        OfficeImageExportFormat.Svg => throw new ArgumentException("SVG output does not encode raster density.", nameof(format)),
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

    internal static double NormalizeDpi(OfficeImageExportFormat format, double dpi) {
        if (double.IsNaN(dpi) || double.IsInfinity(dpi) || dpi <= 0D) {
            throw new ArgumentOutOfRangeException(nameof(dpi), "Raster DPI must be finite and greater than zero.");
        }
        double normalized = Math.Min(GetMaximumDpi(format), Math.Max(GetMinimumDpi(format), dpi));
        return format == OfficeImageExportFormat.Jpeg
            ? Math.Round(normalized, MidpointRounding.AwayFromZero)
            : normalized;
    }

    /// <summary>Encodes an RGBA image using the requested raster format.</summary>
    /// <remarks>
    /// <see cref="OfficeRasterEncodingOptions.MaxEncodedBytes"/> is enforced as bytes are produced, and
    /// <see cref="OfficeRasterEncodingOptions.Metadata"/>, when set, is written into the container.
    /// Cancellation and failure throw without returning partial output.
    /// </remarks>
    /// <param name="image">Image to encode.</param>
    /// <param name="format">Raster output format.</param>
    /// <param name="options">Format settings, output ceiling, and metadata.</param>
    /// <param name="cancellationToken">Cancels encoding.</param>
    /// <returns>The encoded bytes.</returns>
    public static byte[] Encode(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        OfficeRasterEncodingOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(image);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeRasterEncodingOptions effective = (options ?? new OfficeRasterEncodingOptions()).Snapshot();
        if (effective.Metadata != null) return EncodeWithMetadata(image, format, effective, cancellationToken);
        if (effective.MaxEncodedBytes == OfficeRasterGuards.MaxEncodedBytes && !cancellationToken.CanBeCanceled) return EncodeUnbounded(image, format, effective);
        return Encode(image, format, effective, effective.MaxEncodedBytes, cancellationToken);
    }

    private static byte[] EncodeUnbounded(OfficeRasterImage image, OfficeImageExportFormat format, OfficeRasterEncodingOptions options) {
        OfficeRasterEncodingOptions effective = options.Resolve(format);
        return format switch {
            OfficeImageExportFormat.Png => OfficePngWriter.Encode(
                image,
                effective.Png ?? throw new InvalidOperationException("PNG encoding options cannot be null.")),
            OfficeImageExportFormat.Jpeg => OfficeJpegCodec.Encode(
                image,
                effective.Jpeg ?? throw new InvalidOperationException("JPEG encoding options cannot be null.")),
            OfficeImageExportFormat.Tiff => OfficeTiffCodec.Encode(
                image,
                effective.Tiff ?? throw new InvalidOperationException("TIFF encoding options cannot be null.")),
            OfficeImageExportFormat.Webp => OfficeWebpCodec.Encode(image, effective.Webp),
            OfficeImageExportFormat.Bmp or OfficeImageExportFormat.Pbm or OfficeImageExportFormat.Tga or OfficeImageExportFormat.Icon => Encode(image, format, effective, OfficeRasterGuards.MaxEncodedBytes),
            OfficeImageExportFormat.Svg => throw new ArgumentException("SVG output requires a vector renderer.", nameof(format)),
            _ => throw new ArgumentOutOfRangeException(nameof(format))
        };
    }

    // Engines pass the ceiling of the export they belong to.
    internal static byte[] Encode(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        OfficeRasterEncodingOptions? options,
        long maxEncodedBytes,
        CancellationToken cancellationToken = default) {
        var budget = new OfficeImageExportEncodingBudget(maxEncodedBytes);
        return Encode(image, format, options, budget, cancellationToken);
    }

    internal static byte[] Encode(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        OfficeRasterEncodingOptions? options,
        long maxEncodedBytes,
        CancellationToken cancellationToken,
        long additionalRetainedManagedBytes) {
        ArgumentOutOfRangeException.ThrowIfLessThan(additionalRetainedManagedBytes, 0L);
        var budget = new OfficeImageExportEncodingBudget(maxEncodedBytes);
        return Encode(image, format, options, budget, cancellationToken, additionalRetainedManagedBytes);
    }

    internal static byte[] Encode(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        OfficeRasterEncodingOptions? options,
        OfficeImageExportEncodingBudget budget,
        CancellationToken cancellationToken) =>
        Encode(image, format, options, budget, cancellationToken, additionalRetainedManagedBytes: 0L);

    private static byte[] Encode(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        OfficeRasterEncodingOptions? options,
        OfficeImageExportEncodingBudget budget,
        CancellationToken cancellationToken,
        long additionalRetainedManagedBytes) {
        ArgumentNullException.ThrowIfNull(image);
        ArgumentNullException.ThrowIfNull(budget);
        OfficeRasterEncodingOptions effective =
            (options ?? new OfficeRasterEncodingOptions()).Resolve(format);
        if (format == OfficeImageExportFormat.Bmp) {
            return OfficeBmpWriter.Encode(image, effective, budget, cancellationToken, additionalRetainedManagedBytes);
        }
        using var output = new OfficeImageExportEncodingMemoryStream(
            budget,
            cancellationToken,
            checked(GetRetainedManagedBytes(image, format, effective) + additionalRetainedManagedBytes));
        if (format == OfficeImageExportFormat.Webp) effective.Webp.RetainedManagedBytes = checked(effective.Webp.RetainedManagedBytes + additionalRetainedManagedBytes);
        try {
            EncodeToCore(image, format, output, effective, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return output.ToBoundedArray();
        } catch {
            // A failed encode keeps nothing, so a later output in the same batch can use the bytes it had written.
            output.ReleaseReservation();
            throw;
        }
    }

    private static long GetRetainedManagedBytes(
        OfficeRasterImage image,
        OfficeImageExportFormat format,
        OfficeRasterEncodingOptions options) {
        long retained = checked(image.PixelBuffer.LongLength + 24L);
        if (format == OfficeImageExportFormat.Webp) return checked(retained + options.Webp.RetainedManagedBytes);
        if (format != OfficeImageExportFormat.Jpeg) return retained;

        OfficeJpegEncodeOptions jpeg = options.Jpeg;
        retained = checked(retained + jpeg.RetainedManagedBytes);
        if (jpeg.Metadata.ExifBuffer != null) retained = checked(retained + jpeg.Metadata.ExifBuffer.LongLength + 24L);
        if (jpeg.Metadata.XmpBuffer != null) retained = checked(retained + jpeg.Metadata.XmpBuffer.LongLength + 24L);
        if (jpeg.Metadata.IccBuffer != null) retained = checked(retained + jpeg.Metadata.IccBuffer.LongLength + 24L);
        return retained;
    }
}
