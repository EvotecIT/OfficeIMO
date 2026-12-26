namespace OfficeIMO.Drawing;

/// <summary>
/// Decodes PNG and baseline JPEG images that are too large to hold at full size, averaging whole blocks of source
/// pixels while the rows are read, so only the reduced image is ever allocated.
/// </summary>
internal static class OfficeRasterReducedDecoder {
    /// <summary>Largest source image that is read at a reduced size.</summary>
    internal const long MaximumSourcePixels = 8L * OfficeRasterGuards.MaxPixels;

    /// <summary>
    /// Finds the size and format of a PNG or JPEG without the size limits that apply to a full decode.
    /// </summary>
    internal static bool TryIdentify(byte[] bytes, out OfficeImageFormat format, out int width, out int height) {
        format = OfficeImageFormat.Unknown;
        if (OfficePngReader.TryReadSize(bytes, out width, out height)) format = OfficeImageFormat.Png;
        else if (OfficeJpegReader.TryReadBaselineSize(bytes, out width, out height)) format = OfficeImageFormat.Jpeg;
        return format != OfficeImageFormat.Unknown && (long)width * height <= MaximumSourcePixels;
    }

    /// <summary>
    /// Chooses how many source pixels one decoded pixel covers along each axis: at least enough to fit
    /// <paramref name="maximumPixels"/>, and otherwise as many as leave two decoded pixels for every output pixel.
    /// </summary>
    internal static int ChooseReduction(OfficeImageFormat format, int width, int height,
        double targetWidth, double targetHeight, long maximumPixels) {
        if (maximumPixels < 1L) return 0;
        double detail = Math.Min(width / Math.Max(1D, targetWidth), height / Math.Max(1D, targetHeight)) / 2D;
        long reduction = Math.Max(1L, (long)Math.Min(detail, Math.Min(width, height)));
        if (format == OfficeImageFormat.Jpeg) reduction = reduction >= 8L ? 8L : reduction >= 4L ? 4L : reduction >= 2L ? 2L : 1L;
        if (format == OfficeImageFormat.Jpeg) {
            while (!Fits(reduction)) {
                reduction *= 2L;
                if (reduction > 8L) return 0;
            }
            return (int)reduction;
        }
        // The reduced size only shrinks as the reduction grows, so the smallest one that fits can be bisected.
        for (long largest = Math.Max(reduction, Math.Max(width, height)); reduction < largest;) {
            long middle = (reduction + largest) / 2L;
            if (Fits(middle)) largest = middle; else reduction = middle + 1L;
        }
        return (int)reduction;

        bool Fits(long factor) => ReducedLength(width, factor) * ReducedLength(height, factor) <= maximumPixels;
    }

    internal static long ReducedLength(int length, long reduction) => (length + reduction - 1L) / reduction;

    internal static bool TryDecode(byte[] bytes, OfficeImageFormat format, int reduction,
        CancellationToken cancellationToken, out OfficeRasterImage? image) {
        image = null;
        if (reduction < 1) return false;
        try {
            if (format == OfficeImageFormat.Png) return OfficePngReader.TryDecodeReduced(bytes, reduction, cancellationToken, out image);
            if (format != OfficeImageFormat.Jpeg) return false;
            byte[] rgba = OfficeJpegReader.DecodeRgba32(bytes, out int width, out int height,
                new OfficeJpegDecodeOptions(highQualityChroma: true, allowTruncated: false, ignoreExifOrientation: false, reduction),
                cancellationToken);
            image = OfficeRasterImage.FromOwnedRgba32(width, height, rgba);
            return true;
        } catch (Exception exception) when (exception is FormatException or ArgumentException or IndexOutOfRangeException or
            OverflowException or InvalidDataException) {
            image = null;
            return false;
        }
    }
}
