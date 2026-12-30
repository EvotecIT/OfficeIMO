namespace OfficeIMO.Drawing;

internal static partial class OfficeTiffCodec {
    private static bool TryDecodePixelSegments(
        byte[] encodedBytes,
        IReadOnlyDictionary<int, TiffEntry> entries,
        bool littleEndian,
        int width,
        int height,
        int samples,
        int sampleBytes,
        int sampleBits,
        int packedBits,
        int photometric,
        int compression,
        int planarConfiguration,
        int predictor,
        bool floating,
        int baseSamples,
        int alphaIndex,
        OfficeRasterDecodeOptions options,
        TiffValidationBudget? validationBudget,
        bool retainPixels,
        out byte[] source, out TiffJpegColorTransform? jpegColor,
        bool returnsSamples = false) {
        source = Array.Empty<byte>();
        jpegColor = null;
        if (compression == 6 || compression == 7) return TryDecodeJpegSegments(encodedBytes, entries, littleEndian, width, height,
            samples, sampleBytes, sampleBits, photometric, planarConfiguration, options, validationBudget, retainPixels, out source, out jpegColor, legacy: compression == 6);
        if (sampleBits == 12) return TryDecodePacked12Segments(encodedBytes, entries, littleEndian, width, height,
            samples, compression, planarConfiguration, options, validationBudget, retainPixels, out source);
        if (packedBits != 0) return TryDecodePackedSegments(encodedBytes, entries, littleEndian,
            width, height, packedBits, photometric, compression, options, validationBudget, retainPixels, out source);
        if (planarConfiguration != 1 && planarConfiguration != 2 ||
            (predictor < 1 || predictor > 3) || samples < 1 ||
            (sampleBytes != 1 && sampleBytes != 2 && sampleBytes != 3 && sampleBytes != 4 && sampleBytes != 8)) return false;

        bool hasStrips = entries.ContainsKey(273) || entries.ContainsKey(279);
        bool hasTiles = entries.ContainsKey(324) || entries.ContainsKey(325) ||
                        entries.ContainsKey(322) || entries.ContainsKey(323);
        if (hasStrips == hasTiles) return false;

        int sourceLength = OfficeRasterGuards.EnsureByteCount(
            (long)width * height * samples * sampleBytes,
            "TIFF decoded source pixels exceed the managed limit.");

        if (hasStrips) {
            if (!TryReadRowsPerStrip(encodedBytes, entries, littleEndian, height, out int rowsPerStrip) ||
                rowsPerStrip < 1) return false;
            int segmentsPerPlane = checked((height + rowsPerStrip - 1) / rowsPerStrip);
            int segmentCount = checked(segmentsPerPlane * (planarConfiguration == 2 ? samples : 1));
            int segmentSamples = planarConfiguration == 2 ? 1 : samples;
            int maximumRows = Math.Min(rowsPerStrip, height);
            int maximumDecodedSegment = checked(maximumRows * width * segmentSamples * sampleBytes);
            int predictorRowBytes = predictor == 3 ? checked(width * segmentSamples * sampleBytes) : 0;
            int scratchLength = retainPixels && planarConfiguration == 1 ? 0 : maximumDecodedSegment;
            long segmentMetadataBytes = checked((long)segmentCount * 2L * sizeof(int));
            int finalRgbaLength = retainPixels && !returnsSamples
                ? OfficeRasterGuards.EnsureByteCount(
                    (long)width * height * 4L,
                    "TIFF RGBA output exceeds the managed limit.")
                : 0;
            if (!IsTiffDecodeWorkingSetWithinLimit(
                    encodedBytes.LongLength,
                    sourceLength,
                    scratchLength,
                    finalRgbaLength,
                    segmentMetadataBytes,
                    retainPixels,
                    compression,
                    maximumCompressedSegmentLength: 0,
                    maximumDecodedSegment,
                    checked(options.RetainedManagedBytes + predictorRowBytes))) return false;
            if (!TryReadValues(encodedBytes, entries, 273, littleEndian, segmentCount,
                    options.CancellationToken, out int[] offsets) ||
                !TryReadValues(encodedBytes, entries, 279, littleEndian, segmentCount,
                    options.CancellationToken, out int[] byteCounts)) return false;

            int maximumCompressedSegment = 0;
            for (int segment = 0; segment < segmentCount; segment++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                if (!HasSegment(encodedBytes, offsets[segment], byteCounts[segment])) return false;
                int strip = planarConfiguration == 2 ? segment % segmentsPerPlane : segment;
                int rowStart = checked(strip * rowsPerStrip);
                if (rowStart >= height) return false;
                int rows = Math.Min(rowsPerStrip, height - rowStart);
                int expected = checked(rows * width * segmentSamples * sampleBytes);
                if (validationBudget != null &&
                    !validationBudget.TryReserve(byteCounts[segment], expected)) return false;
                maximumCompressedSegment = Math.Max(maximumCompressedSegment, byteCounts[segment]);
            }
            if (!IsTiffDecodeWorkingSetWithinLimit(
                    encodedBytes.LongLength,
                    sourceLength,
                    scratchLength,
                    finalRgbaLength,
                    segmentMetadataBytes,
                    retainPixels,
                    compression,
                    maximumCompressedSegment,
                    maximumDecodedSegment,
                    checked(options.RetainedManagedBytes + predictorRowBytes))) return false;
            if (retainPixels) source = AllocateDecodedSamples(sourceLength);
            byte[]? scratch = scratchLength > 0 ? new byte[scratchLength] : null;

            for (int segment = 0; segment < segmentCount; segment++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                int plane = planarConfiguration == 2 ? segment / segmentsPerPlane : 0;
                int strip = planarConfiguration == 2 ? segment % segmentsPerPlane : segment;
                int rowStart = checked(strip * rowsPerStrip);
                int rows = Math.Min(rowsPerStrip, height - rowStart);
                int expected = checked(rows * width * segmentSamples * sampleBytes);
                byte[] decoded = retainPixels && planarConfiguration == 1
                    ? source
                    : scratch!;
                int decodedOffset = retainPixels && planarConfiguration == 1
                    ? checked(rowStart * width * samples * sampleBytes)
                    : 0;
                if (!TryDecodeStrip(encodedBytes, offsets[segment], byteCounts[segment], compression,
                        decoded, decodedOffset, expected, options.CancellationToken)) return false;
                if (predictor == 2) ReverseHorizontalPredictor(decoded, decodedOffset, rows, width,
                    segmentSamples, sampleBytes, littleEndian, options.CancellationToken);
                if (predictor == 3) ReverseFloatingPredictor(decoded, decodedOffset, rows, width,
                    segmentSamples, sampleBytes, littleEndian, options.CancellationToken);
                if (floating && !retainPixels) ValidateFloatingSamples(decoded, decodedOffset, width, width, rows,
                    segmentSamples, planarConfiguration == 2 ? (plane < baseSamples ? 1 : 0) : baseSamples,
                    planarConfiguration == 2 ? (plane == alphaIndex ? 0 : -1) : alphaIndex,
                    sampleBytes, littleEndian, options.CancellationToken);
                if (retainPixels && planarConfiguration == 2) {
                    CopyPlanarRows(decoded, source, plane, samples, sampleBytes, width, rowStart, rows, options);
                }
            }
            return true;
        }

        if (!TryReadScalar(encodedBytes, entries, 322, littleEndian, out int tileWidth) ||
            !TryReadScalar(encodedBytes, entries, 323, littleEndian, out int tileHeight) ||
            tileWidth < 1 || tileHeight < 1) return false;
        int tilesAcross = checked((width + tileWidth - 1) / tileWidth);
        int tilesDown = checked((height + tileHeight - 1) / tileHeight);
        int segmentsPerTilePlane = checked(tilesAcross * tilesDown);
        int tileSegmentCount = checked(segmentsPerTilePlane * (planarConfiguration == 2 ? samples : 1));
        int tileSamples = planarConfiguration == 2 ? 1 : samples;
        int tileByteLength = OfficeRasterGuards.EnsureByteCount(
            (long)tileWidth * tileHeight * tileSamples * sampleBytes,
            "TIFF decoded tile exceeds the managed limit.");
        int tilePredictorRowBytes = predictor == 3 ? checked(tileWidth * tileSamples * sampleBytes) : 0;
        long tileMetadataBytes = checked((long)tileSegmentCount * 2L * sizeof(int));
        int tileFinalRgbaLength = retainPixels && !returnsSamples
            ? OfficeRasterGuards.EnsureByteCount(
                (long)width * height * 4L,
                "TIFF RGBA output exceeds the managed limit.")
            : 0;
        if (!IsTiffDecodeWorkingSetWithinLimit(
                encodedBytes.LongLength,
                sourceLength,
                tileByteLength,
                tileFinalRgbaLength,
                tileMetadataBytes,
                retainPixels,
                compression,
                maximumCompressedSegmentLength: 0,
                tileByteLength,
                checked(options.RetainedManagedBytes + tilePredictorRowBytes))) return false;
        if (!TryReadValues(encodedBytes, entries, 324, littleEndian, tileSegmentCount,
                options.CancellationToken, out int[] tileOffsets) ||
            !TryReadValues(encodedBytes, entries, 325, littleEndian, tileSegmentCount,
                options.CancellationToken, out int[] tileByteCounts)) return false;

        int maximumCompressedTile = 0;
        for (int segment = 0; segment < tileSegmentCount; segment++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (!HasSegment(encodedBytes, tileOffsets[segment], tileByteCounts[segment])) return false;
            if (validationBudget != null &&
                !validationBudget.TryReserve(tileByteCounts[segment], tileByteLength)) return false;
            maximumCompressedTile = Math.Max(maximumCompressedTile, tileByteCounts[segment]);
        }
        if (!IsTiffDecodeWorkingSetWithinLimit(
                encodedBytes.LongLength,
                sourceLength,
                tileByteLength,
                tileFinalRgbaLength,
                tileMetadataBytes,
                retainPixels,
                compression,
                maximumCompressedTile,
                tileByteLength,
                checked(options.RetainedManagedBytes + tilePredictorRowBytes))) return false;
        if (retainPixels) source = AllocateDecodedSamples(sourceLength);
        var tileDecoded = new byte[tileByteLength];
        for (int segment = 0; segment < tileSegmentCount; segment++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            int plane = planarConfiguration == 2 ? segment / segmentsPerTilePlane : 0;
            int tile = planarConfiguration == 2 ? segment % segmentsPerTilePlane : segment;
            int tileX = checked((tile % tilesAcross) * tileWidth);
            int tileY = checked((tile / tilesAcross) * tileHeight);
            if (!TryDecodeStrip(encodedBytes, tileOffsets[segment], tileByteCounts[segment], compression,
                    tileDecoded, 0, tileByteLength, options.CancellationToken)) return false;
            if (predictor == 2) ReverseHorizontalPredictor(tileDecoded, 0, tileHeight, tileWidth,
                tileSamples, sampleBytes, littleEndian, options.CancellationToken);
            if (predictor == 3) ReverseFloatingPredictor(tileDecoded, 0, tileHeight, tileWidth,
                tileSamples, sampleBytes, littleEndian, options.CancellationToken);
            if (floating && !retainPixels) ValidateFloatingSamples(tileDecoded, 0, tileWidth,
                Math.Min(tileWidth, width - tileX), Math.Min(tileHeight, height - tileY), tileSamples,
                planarConfiguration == 2 ? (plane < baseSamples ? 1 : 0) : baseSamples,
                    planarConfiguration == 2 ? (plane == alphaIndex ? 0 : -1) : alphaIndex,
                sampleBytes, littleEndian, options.CancellationToken);
            if (retainPixels) {
                CopyTile(tileDecoded, source, plane, planarConfiguration, samples, sampleBytes, width, height,
                    tileX, tileY, tileWidth, tileHeight, options);
            }
        }
        return true;
    }

    // Decoding succeeds only after the strips or tiles have written every sample.
    private static byte[] AllocateDecodedSamples(int length) =>
#if NET8_0_OR_GREATER
        GC.AllocateUninitializedArray<byte>(length);
#else
        new byte[length];
#endif

    internal static bool IsTiffDecodeWorkingSetWithinLimit(
        long encodedLength,
        int sourceLength,
        int scratchLength,
        int finalRgbaLength,
        long segmentMetadataBytes,
        bool retainPixels,
        int compression,
        int maximumCompressedSegmentLength,
        int maximumDecodedSegmentLength,
        long retainedManagedBytes = 0L) {
        if (encodedLength < 0L || sourceLength < 0 || scratchLength < 0 || finalRgbaLength < 0 ||
            segmentMetadataBytes < 0L || maximumCompressedSegmentLength < 0 ||
            maximumDecodedSegmentLength < 0 || retainedManagedBytes < 0L) return false;
        try {
            long retainedSourceBytes = retainPixels ? sourceLength : 0L;
            bool usesCodecTemporaries = compression == (int)OfficeTiffCompression.Deflate ||
                compression == 32946 || IsTiffFaxCompression(compression);
            long codecTemporaryBytes = usesCodecTemporaries
                ? checked((long)maximumCompressedSegmentLength + maximumDecodedSegmentLength)
                : 0L;
            long segmentPeak = checked(
                encodedLength + retainedSourceBytes + scratchLength + segmentMetadataBytes +
                codecTemporaryBytes + retainedManagedBytes + 64L * 1024L);
            long conversionPeak = retainPixels
                ? checked(encodedLength + sourceLength + finalRgbaLength + retainedManagedBytes + 64L * 1024L)
                : 0L;
            return Math.Max(segmentPeak, conversionPeak) <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    // RowsPerStrip is an unsigned TIFF value; UINT_MAX means a single strip.
    // Clamp before signed arithmetic, allocation estimates, or strip-count division.
    private static bool TryReadRowsPerStrip(byte[] bytes, IReadOnlyDictionary<int, TiffEntry> entries,
        bool littleEndian, int height, out int rows) {
        rows = height;
        if (height <= 0) return false;
        if (!entries.TryGetValue(278, out TiffEntry entry)) return true;
        if (entry.Count != 1 || (entry.Type != 3 && entry.Type != 4 && entry.Type != 16)) return false;
        ulong declared = entry.Type == 3 ? (ulong)ReadUInt16(bytes, entry.ValueOffset, littleEndian)
            : entry.Type == 4 ? ReadUInt32(bytes, entry.ValueOffset, littleEndian)
            : ReadUInt64(bytes, entry.ValueOffset, littleEndian);
        if (declared == 0) return false;
        rows = (int)Math.Min((ulong)height, declared);
        return true;
    }

    private static bool HasSegment(byte[] encodedBytes, int offset, int count) =>
        offset >= 0 && count > 0 && offset <= encodedBytes.Length - count;

    private static void CopyPlanarRows(
        byte[] planeBytes,
        byte[] interleaved,
        int plane,
        int samples,
        int sampleBytes,
        int width,
        int rowStart,
        int rows,
        OfficeRasterDecodeOptions options) {
        for (int row = 0; row < rows; row++) {
            if ((row & 31) == 0) options.CancellationToken.ThrowIfCancellationRequested();
            int sourceRow = row * width * sampleBytes;
            int targetRow = checked(((rowStart + row) * width * samples + plane) * sampleBytes);
            for (int x = 0; x < width; x++) {
                if ((x & 0xFFF) == 0) options.CancellationToken.ThrowIfCancellationRequested();
                int target = targetRow + x * samples * sampleBytes;
                int input = sourceRow + x * sampleBytes;
                Buffer.BlockCopy(planeBytes, input, interleaved, target, sampleBytes);
            }
        }
    }

    private static void CopyTile(
        byte[] tile,
        byte[] interleaved,
        int plane,
        int planarConfiguration,
        int samples,
        int sampleBytes,
        int width,
        int height,
        int tileX,
        int tileY,
        int tileWidth,
        int tileHeight,
        OfficeRasterDecodeOptions options) {
        int copyWidth = Math.Min(tileWidth, width - tileX);
        int copyHeight = Math.Min(tileHeight, height - tileY);
        int tileSamples = planarConfiguration == 2 ? 1 : samples;
        for (int row = 0; row < copyHeight; row++) {
            if ((row & 31) == 0) options.CancellationToken.ThrowIfCancellationRequested();
            int sourceRow = row * tileWidth * tileSamples * sampleBytes;
            int targetRow = checked(((tileY + row) * width + tileX) * samples * sampleBytes);
            if (planarConfiguration == 1) {
                Buffer.BlockCopy(tile, sourceRow, interleaved, targetRow, copyWidth * samples * sampleBytes);
            } else {
                for (int x = 0; x < copyWidth; x++) {
                    if ((x & 0xFFF) == 0) options.CancellationToken.ThrowIfCancellationRequested();
                    int target = targetRow + (x * samples + plane) * sampleBytes;
                    int input = sourceRow + x * sampleBytes;
                    Buffer.BlockCopy(tile, input, interleaved, target, sampleBytes);
                }
            }
        }
    }
}
