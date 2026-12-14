using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static class PdfIndexedImageNormalizer {
    internal static bool IsIndexedColorSpace(
        PdfObject? colorSpaceObj,
        Dictionary<int, PdfIndirectObject> objects) =>
        ResolveObject(colorSpaceObj, objects) is PdfArray { Items.Count: >= 1 } colorSpaceArray &&
        ResolveObject(colorSpaceArray.Items[0], objects) is PdfName indexedName &&
        (string.Equals(indexedName.Name, "Indexed", StringComparison.Ordinal) ||
         string.Equals(indexedName.Name, "I", StringComparison.Ordinal));

    internal static bool CanNormalizeColorSpace(
        PdfObject? colorSpaceObj,
        int bitsPerComponent,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        Func<int, long, bool>? colorFunctionEvaluationBudget = null,
        PdfColorFunctionResolutionContext? functionResolutionContext = null) =>
        TryResolveIndexedPaletteDeclaration(
            colorSpaceObj,
            bitsPerComponent,
            objects,
            maxDecodedStreamBytes,
            OfficeIccRenderingIntent.RelativeColorimetric,
            outputIntentColorTransform: null,
            colorFunctionEvaluationBudget,
            functionResolutionContext,
            out _,
            out _,
            out _);

    internal static bool TryBuildPngFile(
        PdfObject? colorSpaceObj,
        int width,
        int height,
        int bitsPerComponent,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        out byte[] pngBytes, CancellationToken cancellationToken = default) =>
        TryBuildPngFile(
            colorSpaceObj,
            width,
            height,
            bitsPerComponent,
            stream,
            objects,
            maxDecodedStreamBytes,
            OfficeIccRenderingIntent.RelativeColorimetric,
            out pngBytes, cancellationToken);

    internal static bool TryBuildPngFile(
        PdfObject? colorSpaceObj,
        int width,
        int height,
        int bitsPerComponent,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        out byte[] pngBytes, CancellationToken cancellationToken = default) {
        return TryBuildPngFile(
            colorSpaceObj,
            width,
            height,
            bitsPerComponent,
            stream,
            objects,
            maxDecodedStreamBytes,
            renderingIntent,
            outputIntentColorTransform: null,
            colorFunctionEvaluationBudget: null,
            decodedPixels: null,
            functionResolutionContext: null,
            out pngBytes, cancellationToken: cancellationToken);
    }

    internal static bool TryBuildPngFile(
        PdfObject? colorSpaceObj,
        int width,
        int height,
        int bitsPerComponent,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        out byte[] pngBytes, CancellationToken cancellationToken = default) =>
        TryBuildPngFile(
            colorSpaceObj,
            width,
            height,
            bitsPerComponent,
            stream,
            objects,
            maxDecodedStreamBytes,
            renderingIntent,
            outputIntentColorTransform,
            colorFunctionEvaluationBudget: null,
            decodedPixels: null,
            functionResolutionContext: null,
            out pngBytes, cancellationToken: cancellationToken);

    internal static bool TryBuildPngFile(
        PdfObject? colorSpaceObj,
        int width,
        int height,
        int bitsPerComponent,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        out byte[] pngBytes, CancellationToken cancellationToken = default) =>
        TryBuildPngFile(
            colorSpaceObj,
            width,
            height,
            bitsPerComponent,
            stream,
            objects,
            maxDecodedStreamBytes,
            renderingIntent,
            outputIntentColorTransform,
            colorFunctionEvaluationBudget,
            decodedPixels: null,
            functionResolutionContext: null,
            out pngBytes, cancellationToken: cancellationToken);

    internal static bool TryBuildPngFile(
        PdfObject? colorSpaceObj,
        int width,
        int height,
        int bitsPerComponent,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        byte[]? decodedPixels,
        out byte[] pngBytes, CancellationToken cancellationToken = default) =>
        TryBuildPngFile(
            colorSpaceObj,
            width,
            height,
            bitsPerComponent,
            stream,
            objects,
            maxDecodedStreamBytes,
            renderingIntent,
            outputIntentColorTransform: null,
            colorFunctionEvaluationBudget: null,
            decodedPixels,
            functionResolutionContext: null,
            out pngBytes, cancellationToken: cancellationToken);

    internal static bool TryBuildPngFile(
        PdfObject? colorSpaceObj,
        int width,
        int height,
        int bitsPerComponent,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        byte[]? decodedPixels,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        out byte[] pngBytes,
        PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        pngBytes = Array.Empty<byte>();
        if (width <= 0 ||
            height <= 0 ||
            !TryResolveIndexedPalette(colorSpaceObj, bitsPerComponent, objects, maxDecodedStreamBytes, renderingIntent, outputIntentColorTransform, colorFunctionEvaluationBudget, functionResolutionContext, out var indexedPalette)) {
            return false;
        }

        // A PNG packed earlier in this read from the same image and mask streams, under the same limit and palette,
        // passed every decode and check below; those depend only on the streams, so it is the result here too.
        if (decodedPixels is null && indexedSoftMaskMemo is not null &&
            stream.Dictionary.Items.TryGetValue("SMask", out PdfObject? memoSoftMaskObject) &&
            ResolveStream(memoSoftMaskObject, objects) is PdfStream memoSoftMask &&
            indexedSoftMaskMemo.Find(stream, memoSoftMask, width, height, bitsPerComponent, maxDecodedStreamBytes, indexedPalette) is { } shared) {
            pngBytes = shared;
            return true;
        }

        byte[] indexedPixels;
        if (decodedPixels is null) {
            if (!TryReadDecodedStreamBytes(stream, objects, maxDecodedStreamBytes, out indexedPixels, cancellationToken)) {
                return false;
            }
        } else if (decodedPixels.Length == 0) {
            return false;
        } else {
            indexedPixels = decodedPixels;
        }

        if (!PdfImageDecodeTransform.TryCreateIndexed(
                stream.Dictionary,
                objects,
                out PdfImageDecodeTransform? decodeTransform) ||
            !PdfImageColorKeyMask.TryCreateDeclaration(
                stream.Dictionary,
                componentCount: 1,
                bitsPerComponent,
                objects,
                out PdfImageColorKeyMask? colorKeyMask)) {
            return false;
        }
        if (PdfImageMaskSemantics.HasSoftMask(stream.Dictionary, objects)) {
            return TryBuildPngFileFromIndexedPixelsWithSoftMask(
                width, height, bitsPerComponent, indexedPalette, decodeTransform, indexedPixels, stream, objects,
                maxDecodedStreamBytes, out pngBytes, decodedPixels is null ? indexedSoftMaskMemo : null, cancellationToken);
        }

        if (colorKeyMask is not null) {
            return TryBuildPngFileFromIndexedPixelsWithColorKeyMask(width, height, bitsPerComponent, indexedPalette, decodeTransform, colorKeyMask, indexedPixels, maxDecodedStreamBytes, out pngBytes, cancellationToken);
        }

        return TryBuildPngFileFromIndexedPixels(width, height, bitsPerComponent, indexedPalette, decodeTransform, indexedPixels, maxDecodedStreamBytes, out pngBytes, cancellationToken);
    }

    private static bool TryResolveIndexedPalette(
        PdfObject? colorSpaceObj,
        int bitsPerComponent,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        out byte[] rgbPalette) {
        rgbPalette = Array.Empty<byte>();
        if (!TryResolveIndexedPaletteDeclaration(
                colorSpaceObj,
                bitsPerComponent,
                objects,
                maxDecodedStreamBytes,
                renderingIntent,
                outputIntentColorTransform,
                colorFunctionEvaluationBudget,
                functionResolutionContext,
                out PdfImageColorSpaceNormalization baseColorSpace,
                out int paletteEntryCount,
                out byte[] lookupBytes)) return false;
        if (!baseColorSpace.TryConsumeEvaluationWork(paletteEntryCount, colorFunctionEvaluationBudget)) return false;
        int baseComponentCount = baseColorSpace.SourceColorCount;
        rgbPalette = new byte[paletteEntryCount * 3];
        var components = new double[baseComponentCount];
        PdfImageColorConversionBuffer conversionBuffer = baseColorSpace.CreateConversionBuffer();
        for (int entry = 0; entry < paletteEntryCount; entry++) {
            int lookupOffset = entry * baseComponentCount;
            int paletteOffset = entry * 3;
            for (int component = 0; component < baseComponentCount; component++) {
                components[component] = baseColorSpace.MapLookupByteToComponent(
                    component,
                    lookupBytes[lookupOffset + component]);
            }
            if (!baseColorSpace.TryConvertComponents(components, conversionBuffer, out OfficeColor color)) return false;
            rgbPalette[paletteOffset] = color.R;
            rgbPalette[paletteOffset + 1] = color.G;
            rgbPalette[paletteOffset + 2] = color.B;
        }

        return true;
    }

    private static bool TryResolveIndexedPaletteDeclaration(
        PdfObject? colorSpaceObj,
        int bitsPerComponent,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        OfficeIccRenderingIntent renderingIntent,
        PdfOutputIntentColorTransform? outputIntentColorTransform,
        Func<int, long, bool>? colorFunctionEvaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        out PdfImageColorSpaceNormalization baseColorSpace,
        out int paletteEntryCount,
        out byte[] lookupBytes) {
        baseColorSpace = null!;
        paletteEntryCount = 0;
        lookupBytes = Array.Empty<byte>();
        if (bitsPerComponent != 1 && bitsPerComponent != 2 && bitsPerComponent != 4 && bitsPerComponent != 8) return false;
        if (ResolveObject(colorSpaceObj, objects) is not PdfArray colorSpaceArray ||
            colorSpaceArray.Items.Count < 4 ||
            ResolveObject(colorSpaceArray.Items[0], objects) is not PdfName indexedName ||
            (!string.Equals(indexedName.Name, "Indexed", StringComparison.Ordinal) &&
             !string.Equals(indexedName.Name, "I", StringComparison.Ordinal)) ||
            ResolveObject(colorSpaceArray.Items[2], objects) is not PdfNumber highValueNumber) return false;

        int highValue = (int)highValueNumber.Value;
        if (highValue < 0 || highValue > 255) return false;
        PdfObject? baseColorSpaceObject = colorSpaceArray.Items[1];
        string baseColorSpaceName = ResolveObject(baseColorSpaceObject, objects) is PdfName baseName
            ? baseName.Name
            : string.Empty;
        if (!PdfImageColorSpaceNormalization.TryResolve(
                baseColorSpaceObject,
                baseColorSpaceName,
                objects,
                maxDecodedStreamBytes,
                renderingIntent,
                outputIntentColorTransform,
                colorFunctionEvaluationBudget,
                functionResolutionContext,
                out baseColorSpace) ||
            baseColorSpace.Kind is PdfPageColorSpaceKind.Indexed or PdfPageColorSpaceKind.Pattern) return false;

        paletteEntryCount = highValue + 1;
        if (!baseColorSpace.CanConvertPixelCount(paletteEntryCount)) return false;
        int expectedLookupLength = paletteEntryCount * baseColorSpace.SourceColorCount;
        return TryReadIndexedLookupBytes(
                colorSpaceArray.Items[3],
                objects,
                Math.Min(expectedLookupLength, maxDecodedStreamBytes),
                out lookupBytes,
                maxDecodedStreamBytes) &&
            lookupBytes.Length >= expectedLookupLength;
    }

    // Producers often end a lookup table with a newline or padding. Viewers use the leading entries, so a few trailing
    // bytes beyond the palette are read and dropped instead of rejecting the colour space.
    private const int IndexedLookupTrailingBytes = 4096;

    /// <summary>
    /// Reads at most <paramref name="maxLookupBytes"/> leading lookup bytes, ignoring bounded trailing data. Decoding never
    /// exceeds <paramref name="maxDecodedBytes"/>.
    /// </summary>
    internal static bool TryReadIndexedLookupBytes(
        PdfObject? lookupObject,
        Dictionary<int, PdfIndirectObject> objects,
        int maxLookupBytes,
        out byte[] lookupBytes,
        int maxDecodedBytes = int.MaxValue) {
        lookupBytes = Array.Empty<byte>();
        if (maxLookupBytes <= 0) return false;
        int maxReadBytes = Math.Min(maxDecodedBytes,
            maxLookupBytes > int.MaxValue - IndexedLookupTrailingBytes ? int.MaxValue : maxLookupBytes + IndexedLookupTrailingBytes);
        PdfObject? resolvedLookup = ResolveObject(lookupObject, objects);
        if (resolvedLookup is PdfStringObj lookupString) {
            if (lookupString.RawBytes.Length > maxReadBytes) return false;
            lookupBytes = Truncate(lookupString.RawBytes, maxLookupBytes);
            return true;
        }

        if (resolvedLookup is PdfStream lookupStream) {
            if (Filters.StreamDecoder.GetUnsupportedFilters(lookupStream.Dictionary, objects).Count != 0) {
                return false;
            }

            try {
                lookupBytes = Truncate(Filters.StreamDecoder.DecodeRequired(lookupStream, objects, maxReadBytes), maxLookupBytes);
                return lookupBytes.Length > 0;
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
                throw;
            } catch (InvalidDataException) {
                return false;
            }
        }

        return false;
    }

    private static byte[] Truncate(byte[] bytes, int length) {
        if (bytes.Length <= length) return bytes;
        var leading = new byte[length];
        Buffer.BlockCopy(bytes, 0, leading, 0, length);
        return leading;
    }

    private static bool TryReadDecodedStreamBytes(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        out byte[] bytes, CancellationToken cancellationToken) {
        return PdfImageStreamDecoder.TryDecode(stream, objects, out bytes, maxDecodedStreamBytes, cancellationToken) && bytes.Length > 0;
    }

    private static bool TryBuildPngFileFromIndexedPixels(
        int width,
        int height,
        int bitsPerComponent,
        byte[] rgbPalette,
        PdfImageDecodeTransform? decodeTransform,
        byte[] indexedPixels,
        int maxDecodedStreamBytes,
        out byte[] pngBytes, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        pngBytes = Array.Empty<byte>();
        if (indexedPixels.Length == 0 || rgbPalette.Length == 0 || rgbPalette.Length % 3 != 0) {
            return false;
        }

        if (!PdfImageBufferLimits.TryGetScanlineBufferSize(
                width,
                height,
                3,
                maxDecodedStreamBytes,
                out _,
                out _)) {
            return false;
        }

        long sourceRowLengthLong = ((long)width * bitsPerComponent + 7) / 8;
        long expectedLengthLong = sourceRowLengthLong * height;
        if (sourceRowLengthLong > int.MaxValue || expectedLengthLong > int.MaxValue) {
            return false;
        }

        int sourceRowLength = (int)sourceRowLengthLong;
        int expectedLength = (int)expectedLengthLong;
        if (indexedPixels.Length < expectedLength) {
            return false;
        }

        // Keep the source palette instead of expanding every sample to RGB: a page-sized 1-bit scan
        // stays a 1-bit indexed PNG rather than a 24-bit image. Decoded colors are identical.
        int paletteEntryCount = rgbPalette.Length / 3;
        int sampleCount = 1 << bitsPerComponent;
        var indexMap = new byte[sampleCount];
        bool identity = true;
        int highestIndex = 0;
        for (int sample = 0; sample < sampleCount; sample++) {
            int paletteIndex = decodeTransform is null
                ? sample
                : decodeTransform.TransformIndexedSample(sample, bitsPerComponent, paletteEntryCount - 1);
            paletteIndex = ClampPaletteIndex(paletteIndex, paletteEntryCount);
            indexMap[sample] = (byte)paletteIndex;
            identity &= paletteIndex == sample;
            if (paletteIndex > highestIndex) highestIndex = paletteIndex;
        }

        int outputBitDepth = highestIndex < sampleCount ? bitsPerComponent : 8;
        int outputPaletteEntries = Math.Min(paletteEntryCount, 1 << outputBitDepth);
        byte[] outputPalette = rgbPalette;
        if (outputPaletteEntries != paletteEntryCount) {
            outputPalette = new byte[outputPaletteEntries * 3];
            Buffer.BlockCopy(rgbPalette, 0, outputPalette, 0, outputPalette.Length);
        }

        int outputRowLength = (int)(((long)width * outputBitDepth + 7) / 8);
        bool copyRows = identity && outputBitDepth == bitsPerComponent;
        // Rows go straight into the PNG's stored blocks; the output starts zeroed like a fresh scanline buffer.
        pngBytes = OfficePngWriter.EncodeStoredScanlines(width, height, outputBitDepth, 3, outputPalette, (scanlines, start) => {
            for (int row = 0; row < height; row++) {
                cancellationToken.ThrowIfCancellationRequested();
                int outputRow = start + row * (1 + outputRowLength) + 1;
                int sourceRow = row * sourceRowLength;
                if (copyRows) {
                    Buffer.BlockCopy(indexedPixels, sourceRow, scanlines, outputRow, sourceRowLength);
                    continue;
                }

                for (int pixel = 0; pixel < width; pixel++) {
                    if ((pixel & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                    int paletteIndex = indexMap[ReadIndexedPixel(indexedPixels, sourceRow, pixel, bitsPerComponent)];
                    if (outputBitDepth == 8) {
                        scanlines[outputRow + pixel] = (byte)paletteIndex;
                    } else {
                        int bitOffset = pixel * outputBitDepth;
                        scanlines[outputRow + bitOffset / 8] |= (byte)(paletteIndex << (8 - outputBitDepth - bitOffset % 8));
                    }
                }
            }
        });
        return true;
    }

    private static bool TryBuildPngFileFromIndexedPixelsWithColorKeyMask(
        int width,
        int height,
        int bitsPerComponent,
        byte[] rgbPalette,
        PdfImageDecodeTransform? decodeTransform,
        PdfImageColorKeyMask colorKeyMask,
        byte[] indexedPixels,
        int maxDecodedStreamBytes,
        out byte[] pngBytes, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        pngBytes = Array.Empty<byte>();
        if (indexedPixels.Length == 0 || rgbPalette.Length == 0 || rgbPalette.Length % 3 != 0) {
            return false;
        }

        if (!PdfImageBufferLimits.TryGetScanlineBufferSize(
                width,
                height,
                4,
                maxDecodedStreamBytes,
                out _,
                out int scanlineBytes)) {
            return false;
        }

        long sourceRowLengthLong = ((long)width * bitsPerComponent + 7) / 8;
        long expectedLengthLong = sourceRowLengthLong * height;
        long outputRowLengthLong = (long)width * 4;
        if (sourceRowLengthLong > int.MaxValue ||
            expectedLengthLong > int.MaxValue ||
            outputRowLengthLong > int.MaxValue) {
            return false;
        }

        int sourceRowLength = (int)sourceRowLengthLong;
        int expectedLength = (int)expectedLengthLong;
        int outputRowLength = (int)outputRowLengthLong;
        if (indexedPixels.Length < expectedLength) {
            return false;
        }

        byte[] scanlines = new byte[scanlineBytes];
        int paletteEntryCount = rgbPalette.Length / 3;
        for (int row = 0; row < height; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            int outputRow = row * (1 + outputRowLength);
            int sourceRow = row * sourceRowLength;
            scanlines[outputRow] = 0;

            for (int pixel = 0; pixel < width; pixel++) {
                if ((pixel & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                int rawPaletteIndex = ReadIndexedPixel(indexedPixels, sourceRow, pixel, bitsPerComponent);
                int paletteIndex = rawPaletteIndex;
                if (decodeTransform is not null) {
                    paletteIndex = decodeTransform.TransformIndexedSample(paletteIndex, bitsPerComponent, paletteEntryCount - 1);
                }
                paletteIndex = ClampPaletteIndex(paletteIndex, paletteEntryCount);

                int paletteOffset = paletteIndex * 3;
                int outputPixel = outputRow + 1 + pixel * 4;
                scanlines[outputPixel] = rgbPalette[paletteOffset];
                scanlines[outputPixel + 1] = rgbPalette[paletteOffset + 1];
                scanlines[outputPixel + 2] = rgbPalette[paletteOffset + 2];
                scanlines[outputPixel + 3] = colorKeyMask.IsTransparentSample(rawPaletteIndex)
                    ? (byte)0
                    : (byte)255;
            }
        }

        pngBytes = OfficePngWriter.EncodeScanlines(
            width,
            height,
            8,
            6,
            scanlines,
            OfficePngCompression.Stored);
        return true;
    }

    private static bool TryBuildPngFileFromIndexedPixelsWithSoftMask(
        int width,
        int height,
        int bitsPerComponent,
        byte[] rgbPalette,
        PdfImageDecodeTransform? decodeTransform,
        byte[] indexedPixels,
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        int maxDecodedStreamBytes,
        out byte[] pngBytes, PdfIndexedSoftMaskPngMemo? indexedSoftMaskMemo, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        pngBytes = Array.Empty<byte>();
        if (!stream.Dictionary.Items.TryGetValue("SMask", out var softMaskObj)) {
            return false;
        }

        PdfStream? softMask = ResolveStream(softMaskObj, objects);
        if (softMask is null) {
            return false;
        }

        int softMaskWidth = ResourceResolver.ReadImageInteger(softMask.Dictionary, "Width", objects);
        int softMaskHeight = ResourceResolver.ReadImageInteger(softMask.Dictionary, "Height", objects);
        int softMaskBitsPerComponent = ResourceResolver.ReadImageInteger(softMask.Dictionary, "BitsPerComponent", objects);
        string softMaskColorSpace = GetNameOrEmpty(softMask.Dictionary.Items.TryGetValue("ColorSpace", out var softMaskColorSpaceObj) ? softMaskColorSpaceObj : null, objects);
        if (softMaskWidth != width ||
            softMaskHeight != height ||
            softMaskBitsPerComponent != 8 ||
            !string.Equals(softMaskColorSpace, "DeviceGray", StringComparison.Ordinal) ||
            !TryReadDecodedStreamBytes(softMask, objects, maxDecodedStreamBytes, out var alphaPixels, cancellationToken)) {
            return false;
        }

        if (indexedPixels.Length == 0 || rgbPalette.Length == 0 || rgbPalette.Length % 3 != 0) {
            return false;
        }

        if (!PdfImageBufferLimits.TryGetScanlineBufferSize(
                width,
                height,
                4,
                maxDecodedStreamBytes,
                out _,
                out int scanlineBytes)) {
            return false;
        }

        long sourceRowLengthLong = ((long)width * bitsPerComponent + 7) / 8;
        long expectedLengthLong = sourceRowLengthLong * height;
        long alphaRowLengthLong = width;
        long expectedAlphaLengthLong = alphaRowLengthLong * height;
        long outputRowLengthLong = (long)width * 4;
        if (sourceRowLengthLong > int.MaxValue ||
            expectedLengthLong > int.MaxValue ||
            expectedAlphaLengthLong > int.MaxValue ||
            outputRowLengthLong > int.MaxValue) {
            return false;
        }

        int sourceRowLength = (int)sourceRowLengthLong;
        int expectedLength = (int)expectedLengthLong;
        int alphaRowLength = (int)alphaRowLengthLong;
        int expectedAlphaLength = (int)expectedAlphaLengthLong;
        int outputRowLength = (int)outputRowLengthLong;
        if (indexedPixels.Length < expectedLength || alphaPixels.Length < expectedAlphaLength) {
            return false;
        }

        if (!PdfImageDecodeTransform.TryCreateColor(softMask.Dictionary, 1, objects, out PdfImageDecodeTransform? alphaDecodeTransform)) {
            return false;
        }
        cancellationToken.ThrowIfCancellationRequested();

        byte[] scanlines = new byte[scanlineBytes];
        int paletteEntryCount = rgbPalette.Length / 3;
        for (int row = 0; row < height; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            int outputRow = row * (1 + outputRowLength);
            int sourceRow = row * sourceRowLength;
            int alphaRow = row * alphaRowLength;
            scanlines[outputRow] = 0;

            for (int pixel = 0; pixel < width; pixel++) {
                if ((pixel & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                int paletteIndex = ReadIndexedPixel(indexedPixels, sourceRow, pixel, bitsPerComponent);
                if (decodeTransform is not null) {
                    paletteIndex = decodeTransform.TransformIndexedSample(paletteIndex, bitsPerComponent, paletteEntryCount - 1);
                }
                paletteIndex = ClampPaletteIndex(paletteIndex, paletteEntryCount);

                int paletteOffset = paletteIndex * 3;
                int outputPixel = outputRow + 1 + pixel * 4;
                scanlines[outputPixel] = rgbPalette[paletteOffset];
                scanlines[outputPixel + 1] = rgbPalette[paletteOffset + 1];
                scanlines[outputPixel + 2] = rgbPalette[paletteOffset + 2];
                scanlines[outputPixel + 3] = TransformColorComponent(alphaPixels[alphaRow + pixel], 0, alphaDecodeTransform);
            }
        }

        pngBytes = OfficePngWriter.EncodeScanlines(
            width,
            height,
            8,
            6,
            scanlines,
            OfficePngCompression.Stored);
        indexedSoftMaskMemo?.Remember(stream, softMask, width, height, bitsPerComponent, maxDecodedStreamBytes, rgbPalette, pngBytes);
        return true;
    }

    private static int ReadIndexedPixel(byte[] indexedPixels, int rowOffset, int pixelIndex, int bitsPerComponent) {
        if (bitsPerComponent == 8) {
            return indexedPixels[rowOffset + pixelIndex];
        }

        int bitOffset = pixelIndex * bitsPerComponent;
        int sourceByte = indexedPixels[rowOffset + bitOffset / 8];
        int shift = 8 - bitsPerComponent - (bitOffset % 8);
        int mask = (1 << bitsPerComponent) - 1;
        return (sourceByte >> shift) & mask;
    }

    private static int ClampPaletteIndex(int value, int paletteEntryCount) {
        if (value <= 0) return 0;
        int maximum = paletteEntryCount - 1;
        return value >= maximum ? maximum : value;
    }

    private static byte TransformColorComponent(byte sample, int componentIndex, PdfImageDecodeTransform? decodeTransform) {
        return decodeTransform is null ? sample : decodeTransform.TransformColorComponent(sample, componentIndex);
    }

    private static string GetNameOrEmpty(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        var resolved = ResolveObject(obj, objects);
        if (resolved is PdfName name) {
            return name.Name;
        }

        return string.Empty;
    }

    private static PdfStream? ResolveStream(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        return PdfObjectLookup.TryResolveReferenceChain(objects, obj, out PdfObject? resolved)
            ? resolved as PdfStream
            : null;
    }

    private static PdfObject? ResolveObject(PdfObject? obj, Dictionary<int, PdfIndirectObject> objects) {
        return PdfObjectLookup.ResolveChain(objects, obj);
    }
}
