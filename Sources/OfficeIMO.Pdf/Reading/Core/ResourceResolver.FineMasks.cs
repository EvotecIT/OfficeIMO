using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class ResourceResolver {
    /// <summary>
    /// Builds the drawing payload of an image whose transparency lies on a grid of its own: an explicit stencil
    /// <c>/Mask</c>, or a soft mask with more samples than the image. Image and mask cover the same unit square
    /// independently of their sizes (ISO 32000-1, 8.9.6.3 and 11.6.5.3), so the finer grid of the two is kept.
    /// </summary>
    private static bool TryCompositeFineMask(PdfStream stream, int width, int height, string? maskKind,
        Dictionary<int, PdfIndirectObject> objects, int maximumBytes, Func<PdfStream, PdfExtractedImagePayload> buildUnmasked,
        PdfColorFunctionResolutionContext? context, out PdfExtractedImagePayload? composite, CancellationToken cancellationToken) {
        composite = null;
        bool explicitMask = maskKind == "explicit-mask-image";
        if (!explicitMask && maskKind != "soft-mask" || width <= 0 || height <= 0 ||
            ResolveStream(stream.Dictionary.Items.TryGetValue(explicitMask ? "Mask" : "SMask", out PdfObject? maskObject) ? maskObject : null, objects)
                is not PdfStream mask) return false;
        int maskWidth = ReadImageInteger(mask.Dictionary, "Width", objects);
        int maskHeight = ReadImageInteger(mask.Dictionary, "Height", objects);
        if (maskWidth <= 0 || maskHeight <= 0) return false;
        // A soft mask no finer than its image, or one with a matte color, takes the ordinary route.
        if (!explicitMask && (maskWidth <= width && maskHeight <= height ||
            mask.Dictionary.Items.TryGetValue("Matte", out PdfObject? matte) && ResolveObject(matte, objects) is not PdfNull)) return false;
        int outputWidth = Math.Max(width, maskWidth), outputHeight = Math.Max(height, maskHeight);
        if (!PdfImageBufferLimits.TryGetScanlineBufferSize(outputWidth, outputHeight, 4, maximumBytes, out int pixelCount, out _) ||
            pixelCount > OfficeRasterGuards.MaxPixels || context != null && pixelCount > context.RemainingFineMaskPixels) return false;
        if (context != null) context.RemainingFineMaskPixels -= pixelCount;

        byte[] opacity;
        if (!explicitMask) {
            if (!TryNormalizeSoftMask(mask, maskWidth, maskHeight, objects, maximumBytes, out opacity, cancellationToken)) return false;
        } else if (!PdfImageMaskNormalizer.TryReadOpacity(maskWidth, maskHeight, mask, objects, maximumBytes, out opacity, cancellationToken)) {
            return false;
        }

        var dictionary = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> pair in stream.Dictionary.Items) {
            if (pair.Key is not ("Mask" or "SMask")) dictionary.Items.Add(pair.Key, pair.Value);
        }
        PdfExtractedImagePayload unmasked = buildUnmasked(new PdfStream(dictionary, stream.Data));
        if (!unmasked.Facts.IsImageFile) return false;
        int[] imageColumns = MapPixelCenters(outputWidth, width), maskColumns = MapPixelCenters(outputWidth, maskWidth);
        int[] imageRows = MapPixelCenters(outputHeight, height), maskRows = MapPixelCenters(outputHeight, maskHeight);
        bool complete = false;
        byte[] png = OfficePngWriter.EncodeStoredScanlines(outputWidth, outputHeight, 8, 6, null, (scanlines, start) => {
            // The rows of an uncompressed payload are read one by one, so the picture is not held a second time.
            int next = 0;
            complete = OfficePngReader.TryReadStoredRows(unmasked.Bytes, width, height, (y, row) => {
                for (; next < outputHeight && imageRows[next] == y; next++) Combine(scanlines, start, next, row, 0);
            }, cancellationToken) && next == outputHeight;
            if (complete || !OfficeRasterImageDecoder.TryDecode(unmasked.Bytes,
                    new OfficeRasterDecodeOptions { CancellationToken = cancellationToken, ApplyExifOrientation = false, KeepSourceColors = true },
                    out OfficeRasterImage? image, out _) || image == null || image.Width != width || image.Height != height) return;
            for (int row = 0; row < outputHeight; row++) {
                if ((row & 63) == 0) cancellationToken.ThrowIfCancellationRequested();
                Combine(scanlines, start, row, image.PixelBuffer, imageRows[row] * width);
            }
            complete = true;
        });
        if (!complete) return false;
        composite = new PdfExtractedImagePayload(png, true, "png", OfficeImageInfo.GetContentType(OfficeImageFormat.Png), true, maskKind, true);
        return true;

        void Combine(byte[] scanlines, int start, int row, byte[] pixels, int imageRow) {
            int target = start + row * (outputWidth * 4 + 1) + 1;
            int maskRow = maskRows[row] * maskWidth;
            for (int column = 0; column < outputWidth; column++, target += 4) {
                int source = (imageRow + imageColumns[column]) * 4;
                scanlines[target] = pixels[source];
                scanlines[target + 1] = pixels[source + 1];
                scanlines[target + 2] = pixels[source + 2];
                int alpha = opacity[maskRow + maskColumns[column]];
                scanlines[target + 3] = (byte)((pixels[source + 3] * alpha + 127) / 255);
            }
        }
    }

    /// <summary>Finds the source sample under the center of each output pixel along one axis.</summary>
    private static int[] MapPixelCenters(int outputLength, int sourceLength) {
        var samples = new int[outputLength];
        for (int index = 0; index < outputLength; index++) {
            samples[index] = (int)((2L * index + 1L) * sourceLength / (2L * outputLength));
        }
        return samples;
    }
}
