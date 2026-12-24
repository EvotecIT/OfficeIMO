using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class ResourceResolver {
    /// <summary>
    /// Decodes an image to eight-bit samples in its own colour space, before its Decode array applies. For a JPEG 2000 image without a
    /// ColorSpace entry, <paramref name="colorSpace"/> and <paramref name="components"/> return what its data declares.
    /// </summary>
    internal static bool TryDecodeEightBitComponents(PdfStream image, Dictionary<int, PdfIndirectObject> objects, int width, int height,
        int bitsPerComponent, int maximumBytes, ref PdfObject? colorSpace, ref int components, out byte[] samples, CancellationToken cancellationToken) {
        samples = Array.Empty<byte>();
        long length = (long)width * height * components;
        if (length > maximumBytes) return false;
        if (IsDctFilterChain(image.Dictionary, objects)) {
            return TryReadDctColorTransform(image.Dictionary, objects, out int? transform, out _) &&
                TryGetDctPayload(image, objects, maximumBytes, out byte[] jpeg) &&
                HasExpectedDctFrame(jpeg, width, height, components) &&
                OfficeJpegCodec.TryDecodeColorComponents(jpeg, transform, usePdfColorTransformDefault: true, out samples,
                    out int decodedWidth, out int decodedHeight, out int decodedComponents, cancellationToken: cancellationToken) &&
                decodedWidth == width && decodedHeight == height && decodedComponents == components && samples.LongLength == length;
        }
        if (IsJpxFilterChain(image.Dictionary, objects)) {
            if (!TryNormalizeJpxImage(image, objects, colorSpace, components, indexed: false, maximumBytes, out PdfStream normalized,
                    out PdfObject? declared, cancellationToken)) return false;
            samples = normalized.Data;
            if (colorSpace is null) components = (int)(samples.LongLength / ((long)width * height));
            colorSpace = declared;
            return samples.LongLength == (long)width * height * components;
        }
        if (bitsPerComponent is not (2 or 4 or 8 or 16) ||
            !PdfImageStreamDecoder.TryDecode(image, objects, out byte[] packed, maximumBytes, cancellationToken)) return false;
        long rowBytes = ((long)width * components * bitsPerComponent + 7L) / 8L;
        if (packed.LongLength < rowBytes * height) return false;
        if (bitsPerComponent == 8 && packed.LongLength == length) {
            samples = packed;
            return true;
        }
        samples = new byte[length];
        int rowSamples = width * components, mask = (1 << Math.Min(bitsPerComponent, 8)) - 1;
        for (int y = 0, target = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            long row = y * rowBytes;
            for (int x = 0; x < rowSamples; x++) {
                if (bitsPerComponent >= 8) {
                    // The high byte of a 16-bit sample is what an eight-bit output shows.
                    samples[target++] = packed[row + (long)x * (bitsPerComponent / 8)];
                } else {
                    int bit = x * bitsPerComponent;
                    int value = packed[row + (bit >> 3)] >> (8 - bitsPerComponent - (bit & 7)) & mask;
                    samples[target++] = (byte)(value * 255 / mask);
                }
            }
        }
        return true;
    }
}
