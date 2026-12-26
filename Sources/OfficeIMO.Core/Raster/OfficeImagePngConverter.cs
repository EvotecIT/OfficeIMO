namespace OfficeIMO.Drawing;

/// <summary>
/// Converts any raster payload the Drawing decoders read to PNG for engines that store PNG. Public callers decode with
/// <see cref="OfficeRasterImageDecoder"/> and encode with <see cref="OfficeRasterImageEncoder"/> or <see cref="OfficePngWriter"/>.
/// </summary>
internal static class OfficeImagePngConverter {
    /// <summary>Attempts to convert a Drawing-supported raster payload to PNG bytes.</summary>
    internal static bool TryConvertToPng(byte[]? imageBytes, out byte[] pngBytes) {
        return TryConvertToPng(imageBytes, options: null, out pngBytes, out _);
    }

    /// <summary>Attempts to convert a selected static raster frame to PNG with typed loss evidence.</summary>
    /// <param name="imageBytes">Encoded raster bytes.</param>
    /// <param name="options">Frame selection, loss, resource, and codec policy.</param>
    /// <param name="pngBytes">The PNG bytes on success, otherwise empty.</param>
    /// <param name="decodeInfo">Source format, frame, loss, and failure evidence.</param>
    /// <param name="cancellationToken">Cancels decoding and encoding.</param>
    internal static bool TryConvertToPng(byte[]? imageBytes, OfficeRasterDecodeOptions? options, out byte[] pngBytes, out OfficeRasterDecodeInfo decodeInfo,
        System.Threading.CancellationToken cancellationToken = default) {
        pngBytes = System.Array.Empty<byte>();
        var effective = options.WithCancellation(cancellationToken) ?? new OfficeRasterDecodeOptions();
        effective.Validate();
        cancellationToken = effective.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        var deep = new OfficeDeepSamples { Keep = effective.KeepDeepSamples };
        effective = effective.WithAdditionalRetainedManagedBytes(0L);
        effective.DeepSamples = deep;
        if (!OfficeRasterImageDecoder.TryDecode(imageBytes, effective, out OfficeRasterImage? image, out decodeInfo)) {
            if (effective.FrameIndex != 0) return false;
            if (!OfficeDibReader.TryDecode(imageBytes, effective, out image)) return false;
            decodeInfo = new OfficeRasterDecodeInfo(OfficeImageFormat.Unknown, 1, 0, succeeded: true, diagnostic: null);
        }

        if (image == null) return false;
        if (decodeInfo.UsedCallerCodec) deep.Rgba = null; // The codec returned eight-bit pixels.
        if (decodeInfo.Format == OfficeImageFormat.Png && imageBytes!.Length > 24) deep.SourceBits = imageBytes[24];
        if (deep.SourceBits > 8) decodeInfo.DeepSourceBits = deep.SourceBits;
        decodeInfo.KeptDeepSamples = deep.Rgba != null;
        bool orientationSwapsAxes = false;
        if (effective.ApplyExifOrientation && decodeInfo.Format == OfficeImageFormat.Webp && imageBytes != null) {
            OfficeImageOrientation orientation = OfficeRasterOrientation.ReadWebpOrientation(imageBytes, cancellationToken);
            if (orientation != OfficeImageOrientation.Normal) {
                long retained = imageBytes.LongLength + (long)image.Width * image.Height * 8;
                if (effective.RetainedManagedBytes > OfficeRasterGuards.MaxDecodedBytes - retained) return false;
                int width = image.Width, height = image.Height;
                byte[] pixels = OfficeRasterOrientation.Apply(image.PixelBuffer, ref width, ref height,
                    (int)orientation, cancellationToken, "Oriented image exceeds supported dimensions.");
                image = OfficeRasterImage.FromOwnedRgba32(width, height, pixels);
                orientationSwapsAxes = orientation >= OfficeImageOrientation.Transpose;
            }
        }

        OfficeImageInfo? sourceInfo = null;
        if (imageBytes != null && OfficeImageReader.TryIdentify(imageBytes, null, cancellationToken, out OfficeImageInfo identified)) {
            sourceInfo = identified;
            if (identified.JpegSampleBits > 8) decodeInfo.DeepSourceBits = identified.JpegSampleBits;
        }

        double? selectedDpiX = decodeInfo.Format == OfficeImageFormat.Tiff
            ? decodeInfo.SelectedFrame?.DpiX
            : null;
        double? selectedDpiY = decodeInfo.Format == OfficeImageFormat.Tiff
            ? decodeInfo.SelectedFrame?.DpiY
            : null;
        var encodeOptions = new OfficePngEncodeOptions();
        if (decodeInfo.Format == OfficeImageFormat.Tiff && selectedDpiX.HasValue && selectedDpiY.HasValue) {
            encodeOptions.DpiX = selectedDpiX.Value;
            encodeOptions.DpiY = selectedDpiY.Value;
        } else if (decodeInfo.Format == OfficeImageFormat.Tiff) {
            encodeOptions.WritePhysicalResolution = false;
        } else if (sourceInfo != null) {
            encodeOptions.DpiX = sourceInfo.DpiX;
            encodeOptions.DpiY = sourceInfo.DpiY;
        } else {
            encodeOptions.WritePhysicalResolution = false;
        }
        if (orientationSwapsAxes) {
            double dpiX = encodeOptions.DpiX;
            encodeOptions.DpiX = encodeOptions.DpiY;
            encodeOptions.DpiY = dpiX;
        }
        if (deep.Rgba != null) {
            // Engines store the samples again in their own way, so a fast PNG is enough.
            encodeOptions.Effort = OfficeImageEncodingEffort.Fast;
            pngBytes = OfficePngWriter.EncodeRgba64(image.Width, image.Height, deep.Rgba, encodeOptions, cancellationToken);
            return true;
        }
        using var output = new System.IO.MemoryStream();
        OfficePngWriter.EncodeTo(image, output, encodeOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        pngBytes = CopyOutput(output, cancellationToken);
        return true;
    }

    internal static bool TryConvertToPng(
        byte[]? imageBytes,
        System.Threading.CancellationToken cancellationToken,
        out byte[] pngBytes) {
        return TryConvertToPng(
            imageBytes,
            new OfficeRasterDecodeOptions { CancellationToken = cancellationToken },
            out pngBytes,
            out _);
    }

    private static byte[] CopyOutput(
        System.IO.MemoryStream output,
        System.Threading.CancellationToken cancellationToken) {
        if (!output.TryGetBuffer(out System.ArraySegment<byte> segment)) return output.ToArray();
        var bytes = new byte[output.Length];
        const int chunkSize = 64 * 1024;
        for (int offset = 0; offset < bytes.Length; offset += chunkSize) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = System.Math.Min(chunkSize, bytes.Length - offset);
            System.Buffer.BlockCopy(segment.Array!, segment.Offset + offset, bytes, offset, count);
        }
        return bytes;
    }

    /// <summary>Attempts to convert an RTF-style raw DIB payload to PNG bytes.</summary>
    internal static bool TryConvertDibToPng(byte[]? dibBytes, out byte[] pngBytes) {
        pngBytes = System.Array.Empty<byte>();
        if (!OfficeDibReader.TryDecode(dibBytes, out OfficeRasterImage? image)) return false;
        pngBytes = OfficePngWriter.Encode(image!);
        return true;
    }
}
