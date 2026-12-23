namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    /// <summary>
    /// Restores the separate VP8 alpha plane in place, including raw/lossless storage and all four filters.
    /// Compressed alpha uses the lossless stream's green channel with implicit canvas dimensions.
    /// </summary>
    private static bool TryApplyVp8Alpha(byte[] bytes, int offset, int length, int width, int height,
        byte[] rgba, long retainedManagedBytes, CancellationToken cancellationToken) {
        if (!OfficeImageReader.HasValidWebpAlphaHeader(bytes, offset, length) ||
            !OfficeRasterGuards.TryEnsurePixelCount(width, height, out int pixelCount) ||
            rgba.LongLength != pixelCount * 4L || retainedManagedBytes > OfficeRasterGuards.MaxDecodedBytes) return false;
        int control = bytes[offset];
        int compression = control & 3;
        uint[]? argb = null;
        if (compression == 0) {
            if (length != pixelCount + 1) return false;
        } else {
            var budget = new Vp8lAllocationBudget();
            if (!budget.TryReserveBytes(retainedManagedBytes) ||
                !TryDecodeVp8lArgb(new LsbBitReader(bytes, offset + 1, length - 1), width, height,
                    budget, cancellationToken, writeRgba: false, out argb, out _)) return false;
        }

        int filter = (control >> 2) & 3;
        for (int y = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++) {
                if ((x & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                int pixel = y * width + x;
                int channel = pixel * 4 + 3;
                int predictor = 0;
                if (filter != 0) {
                    if (y == 0) {
                        if (x != 0) predictor = rgba[channel - 4];
                    } else if (x == 0) {
                        predictor = rgba[channel - width * 4];
                    } else if (filter == 1) {
                        predictor = rgba[channel - 4];
                    } else if (filter == 2) {
                        predictor = rgba[channel - width * 4];
                    } else {
                        predictor = Math.Max(0, Math.Min(255, rgba[channel - 4] +
                            rgba[channel - width * 4] - rgba[channel - width * 4 - 4]));
                    }
                }
                int value = argb == null ? bytes[offset + 1 + pixel] : (byte)(argb[pixel] >> 8);
                rgba[channel] = unchecked((byte)(value + predictor));
            }
        }
        return true;
    }

    /// <summary>
    /// Compresses the alpha plane as the green channel of a lossless stream without its header, or stores it as it is
    /// when that is not smaller.
    /// </summary>
    private static byte[] EncodeVp8Alpha(byte[] rgba, int width, int height, OfficeWebpEncodeOptions options, long retainedOutputBytes,
        CancellationToken cancellationToken, Action<OfficeRasterEncodingCheckpoint>? checkpointObserver) {
        const int losslessHeaderBytes = 5;
        int pixelCount = rgba.Length / 4;
        var plane = new byte[rgba.Length];
        for (int offset = 0; offset < rgba.Length; offset += 4) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            plane[offset + 1] = rgba[offset + 3];
            plane[offset + 3] = 255;
        }
        byte[]? lossless = TryEncodeCompressedVp8l(width, height, hasAlpha: false, plane, pixelCount, 0L,
            checked(options.RetainedManagedBytes + rgba.LongLength + retainedOutputBytes), cancellationToken, checkpointObserver, options.Effort,
            alphaPlane: true);
        bool compressed = lossless != null && lossless.Length - losslessHeaderBytes < pixelCount;
        // The first byte holds the compression method; no filter or preprocessing is used.
        var payload = new byte[1 + (compressed ? lossless!.Length - losslessHeaderBytes : pixelCount)];
        payload[0] = compressed ? (byte)1 : (byte)0;
        if (compressed) {
            Buffer.BlockCopy(lossless!, losslessHeaderBytes, payload, 1, payload.Length - 1);
        } else {
            for (int pixel = 0; pixel < pixelCount; pixel++) payload[1 + pixel] = rgba[pixel * 4 + 3];
        }
        return payload;
    }
}
