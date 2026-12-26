using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static class PdfImageMaskNormalizer {
    /// <summary>
    /// Builds a black PNG that is opaque where the stencil marks the page: at samples that decode to 0 (ISO 32000-1, 8.9.6.2).
    /// </summary>
    internal static bool TryBuildPngFile(
        int width,
        int height,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        out byte[] pngBytes, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        pngBytes = Array.Empty<byte>();
        if (width <= 0 ||
            height <= 0 ||
            !IsImageMask(stream, objects) ||
            !PdfImageBufferLimits.TryGetScanlineBufferSize(
                width,
                height,
                2,
                maxDecodedStreamBytes,
                out _,
                out int scanlineBytes) ||
            !TryReadDecodedStreamBytes(stream, objects, maxDecodedStreamBytes, out var maskPixels, cancellationToken)) {
            return false;
        }

        long sourceRowLengthLong = ((long)width + 7) / 8;
        long expectedLengthLong = sourceRowLengthLong * height;
        long outputRowLengthLong = (long)width * 2;
        if (sourceRowLengthLong > int.MaxValue ||
            expectedLengthLong > int.MaxValue ||
            outputRowLengthLong > int.MaxValue) {
            return false;
        }

        int sourceRowLength = (int)sourceRowLengthLong;
        int expectedLength = (int)expectedLengthLong;
        int outputRowLength = (int)outputRowLengthLong;
        if (maskPixels.Length < expectedLength) {
            return false;
        }

        if (!PdfImageDecodeTransform.TryCreateIndexed(stream.Dictionary, objects, out PdfImageDecodeTransform? decodeTransform)) {
            return false;
        }
        byte[] scanlines = new byte[scanlineBytes];
        for (int row = 0; row < height; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            int outputRow = row * (1 + outputRowLength);
            int sourceRow = row * sourceRowLength;
            scanlines[outputRow] = 0;

            for (int pixel = 0; pixel < width; pixel++) {
                if ((pixel & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                int sample = ReadMaskSample(maskPixels, sourceRow, pixel);
                if (decodeTransform is not null) {
                    sample = decodeTransform.TransformIndexedSample(sample, 1, 1);
                }

                int outputPixel = outputRow + 1 + pixel * 2;
                scanlines[outputPixel] = 0;
                scanlines[outputPixel + 1] = sample == 0 ? (byte)255 : (byte)0;
            }
        }

        pngBytes = OfficePngWriter.EncodeScanlines(
            width,
            height,
            8,
            4,
            scanlines,
            OfficePngCompression.Stored);
        return true;
    }

    /// <summary>Reads one opacity byte per stencil sample: 255 where the stencil marks the page, 0 elsewhere.</summary>
    internal static bool TryReadOpacity(int width, int height, PdfStream stream, Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes, out byte[] opacity, CancellationToken cancellationToken) {
        opacity = Array.Empty<byte>();
        int stride = (int)((width + 7L) / 8L);
        if (!IsImageMask(stream, objects) || (long)width * height > int.MaxValue ||
            !PdfImageDecodeTransform.TryCreateIndexed(stream.Dictionary, objects, out PdfImageDecodeTransform? decode) ||
            !TryReadDecodedStreamBytes(stream, objects, maxDecodedStreamBytes, out byte[] samples, cancellationToken) ||
            samples.LongLength < (long)stride * height) return false;
        int marking = decode is null || decode.TransformIndexedSample(0, 1, 1) == 0 ? 0 : 1;
        opacity = new byte[width * height];
        for (int row = 0; row < height; row++) {
            if ((row & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            for (int column = 0; column < width; column++) {
                if (ReadMaskSample(samples, row * stride, column) == marking) opacity[row * width + column] = 255;
            }
        }
        return true;
    }

    internal static bool IsImageMask(PdfStream stream, Dictionary<int, PdfIndirectObject> objects) {
        return stream.Dictionary.Items.TryGetValue("ImageMask", out var imageMaskObj) &&
            PdfObjectLookup.ResolveChain(objects, imageMaskObj) is PdfBoolean imageMask &&
            imageMask.Value;
    }

    private static bool TryReadDecodedStreamBytes(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        out byte[] bytes, CancellationToken cancellationToken) {
        return PdfImageStreamDecoder.TryDecode(stream, objects, out bytes, maxDecodedStreamBytes, cancellationToken) && bytes.Length > 0;
    }

    private static int ReadMaskSample(byte[] maskPixels, int rowOffset, int pixelIndex) {
        int sourceByte = maskPixels[rowOffset + pixelIndex / 8];
        int shift = 7 - (pixelIndex % 8);
        return (sourceByte >> shift) & 1;
    }
}
