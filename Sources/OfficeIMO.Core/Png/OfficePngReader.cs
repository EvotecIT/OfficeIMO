using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-free PNG decoder for supported PNG images.
/// </summary>
internal static partial class OfficePngReader {
    private static readonly byte[] Signature = { 137, 80, 78, 71, 13, 10, 26, 10 };
#if NET8_0_OR_GREATER
    private const int MaximumPooledScanlineBytes = 16 * 1024 * 1024;
#endif

    /// <summary>
    /// Inspects a PNG container without decoding pixels and reports its declared APNG frame count.
    /// Static PNG files report one frame.
    /// </summary>
    public static bool TryGetFrameCount(byte[]? bytes, out int frameCount) {
        return TryGetFrameCount(bytes, CancellationToken.None, out frameCount);
    }

    internal static bool TryGetFrameCount(
        byte[]? bytes,
        CancellationToken cancellationToken,
        out int frameCount,
        long retainedManagedBytes = 0L) {
        frameCount = 0;
        try {
            return OfficePngContainerValidator.TryValidate(bytes, cancellationToken, int.MaxValue, long.MaxValue,
                out frameCount, out _, out _, retainedManagedBytes);
        } catch (OperationCanceledException) {
            throw;
        } catch {
            frameCount = 0;
            return false;
        }
    }

    /// <summary>
    /// Attempts to decode a PNG image into an RGBA raster buffer.
    /// </summary>
    public static bool TryDecode(byte[] bytes, out OfficeRasterImage? image) {
        return TryDecode(bytes, CancellationToken.None, out image);
    }

    internal static bool TryDecode(
        byte[] bytes,
        CancellationToken cancellationToken,
        out OfficeRasterImage? image) =>
        TryDecode(bytes, cancellationToken, retainedManagedBytes: 0L, out image);

    internal static bool TryDecode(
        byte[] bytes,
        CancellationToken cancellationToken,
        long retainedManagedBytes,
        out OfficeRasterImage? image,
        OfficePngContainerValidation containerValidation = default,
        OfficeDeepSamples? deepSamples = null) {
        image = null;
        PngPayload? payload = null;
        try {
            if (NeedsRowDecoding(bytes, retainedManagedBytes)) {
                return (containerValidation.IsFor(bytes) || OfficePngContainerValidator.TryValidate(bytes, cancellationToken, out _, out _)) &&
                    TryDecodeRows(bytes, reduction: 1, cancellationToken, retainedManagedBytes, out image);
            }
            if (MayHoldLargeStoredRows(bytes) &&
                (containerValidation.IsFor(bytes) || OfficePngContainerValidator.TryValidate(bytes, cancellationToken, out _, out _)) &&
                TryDecodeRows(bytes, reduction: 1, cancellationToken, retainedManagedBytes, out image, onlyStored: true)) {
                if (deepSamples != null) deepSamples.SourceBits = 8;
                return true;
            }
            if (!TryReadPayload(
                    bytes, cancellationToken, includeRgbaOutput: true,
                    retainedManagedBytes, out payload, containerValidation)) {
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (deepSamples != null) deepSamples.SourceBits = payload.BitDepth;
            ushort[]? deep = OfficeDeepSamples.Allocate(deepSamples, payload.Width, payload.Height,
                retainedManagedBytes + bytes.LongLength + payload.Width * (long)payload.Height * 4L,
                payload.ScanlineByteCount + 2L * payload.Stride); // Unfiltering holds two rows beside the inflated ones.
            OfficeRasterImage result;
            if (payload.InterlaceMethod == 0) {
                OfficeRasterGuards.EnsureOutputPixels(payload.Width, payload.Height, "Image dimensions exceed the managed image limit.");
                // Every sequential row writes all of its pixels, so the buffer needs no clearing.
                result = OfficeRasterImage.FromOwnedRgba32(payload.Width, payload.Height,
                    OfficeRasterGuards.AllocateRgba32Uninitialized(payload.Width, payload.Height, "PNG dimensions exceed size limits."));
                DecodeScanlines(payload, result, deep, cancellationToken);
            } else {
                result = new OfficeRasterImage(payload.Width, payload.Height);
                if (!DecodeAdam7Scanlines(payload, result, deep, cancellationToken)) return false;
            }
            if (deepSamples != null) deepSamples.Rgba = deep;

            image = result;
            return true;
        } catch (OperationCanceledException) {
            throw;
        } catch {
            image = null;
            return false;
        } finally {
            payload?.Dispose();
        }
    }

    private static void DecodeScanlines(
        PngPayload payload,
        OfficeRasterImage result,
        ushort[]? deep,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
#if NET8_0_OR_GREATER
        if (payload.ColorType == 6 && payload.BitDepth == 8 && payload.Stride >= 64
            && (System.Runtime.Intrinsics.X86.Ssse3.IsSupported || System.Runtime.Intrinsics.Vector128.IsHardwareAccelerated)) {
            DecodeRgbaScanlines(payload, result, cancellationToken);
            return;
        }
        if (payload.ColorType == 2 && payload.BitDepth == 8 && payload.Transparency == null
            && System.Runtime.Intrinsics.Vector128.IsHardwareAccelerated) {
            DecodeRgbScanlines(payload, result, cancellationToken);
            return;
        }
#endif
        byte[] previous = new byte[payload.Stride];
        cancellationToken.ThrowIfCancellationRequested();
        byte[] current = new byte[payload.Stride];
        int sourceOffset = 0;
        for (int y = 0; y < payload.Height; y++) {
            if ((y & 31) == 0) cancellationToken.ThrowIfCancellationRequested();
            int filter = payload.Scanlines[sourceOffset++];
            CopyBytes(payload.Scanlines, sourceOffset, current, 0, payload.Stride, cancellationToken);
            sourceOffset += payload.Stride;
            Unfilter(current, previous, payload.BytesPerPixel, filter, cancellationToken);
            ExpandScanline(current, payload.Width, y, payload.ColorType, payload.BitDepth,
                payload.Palette, payload.Transparency, result, cancellationToken, deep: deep);

            byte[] temp = previous;
            previous = current;
            current = temp;
            ClearBytes(current, cancellationToken);
        }
    }

    private static bool DecodeAdam7Scanlines(
        PngPayload payload,
        OfficeRasterImage result,
        ushort[]? deep,
        CancellationToken cancellationToken) {
        int[] startX = { 0, 4, 0, 2, 0, 1, 0 };
        int[] startY = { 0, 0, 4, 0, 2, 0, 1 };
        int[] stepX = { 8, 8, 4, 4, 2, 2, 1 };
        int[] stepY = { 8, 8, 8, 4, 4, 2, 2 };
        int sourceOffset = 0;
        int bitsPerPixel = GetBitsPerPixel(payload.ColorType, payload.BitDepth);
        for (int pass = 0; pass < 7; pass++) {
            int passWidth = GetAdam7PassLength(payload.Width, startX[pass], stepX[pass]);
            int passHeight = GetAdam7PassLength(payload.Height, startY[pass], stepY[pass]);
            if (passWidth == 0 || passHeight == 0) continue;
            int stride = OfficeRasterGuards.EnsureByteCount(
                (((long)passWidth * bitsPerPixel) + 7L) / 8L,
                "PNG Adam7 scanline dimensions exceed size limits.");
            cancellationToken.ThrowIfCancellationRequested();
            byte[] previous = new byte[stride];
            cancellationToken.ThrowIfCancellationRequested();
            byte[] current = new byte[stride];
            for (int passY = 0; passY < passHeight; passY++) {
                if ((passY & 31) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (sourceOffset > payload.ScanlineByteCount - stride - 1) return false;
                int filter = payload.Scanlines[sourceOffset++];
                CopyBytes(payload.Scanlines, sourceOffset, current, 0, stride, cancellationToken);
                sourceOffset += stride;
                Unfilter(current, previous, payload.BytesPerPixel, filter, cancellationToken);
                ExpandScanline(current, passWidth, startY[pass] + passY * stepY[pass],
                    payload.ColorType, payload.BitDepth, payload.Palette, payload.Transparency,
                    result, cancellationToken, startX[pass], stepX[pass], deep);

                byte[] temp = previous;
                previous = current;
                current = temp;
                ClearBytes(current, cancellationToken);
            }
        }
        return sourceOffset == payload.ScanlineByteCount;
    }

    /// <summary>Validates that a PNG has a complete, bounded scanline payload without allocating an RGBA raster.</summary>
    internal static bool TryValidateDecodedPayload(byte[] bytes) =>
        TryValidateDecodedPayload(bytes, CancellationToken.None);

    internal static bool TryValidateDecodedPayload(
        byte[] bytes,
        CancellationToken cancellationToken,
        long retainedManagedBytes = 0L,
        OfficePngContainerValidation containerValidation = default) {
        try {
            if (retainedManagedBytes < 0L) return false;
            if (!TryReadPayload(
                    bytes, cancellationToken, includeRgbaOutput: false,
                    retainedManagedBytes, out PngPayload payload, containerValidation)) return false;
            using (payload) {
                if (!ValidatePayloadScanlines(payload, cancellationToken)) return false;
            }
            long retainedPayloadBytes = checked(
                retainedManagedBytes + payload.ScanlineByteCount +
                (payload.Palette?.LongLength ?? 0L) +
                (payload.Transparency?.LongLength ?? 0L));
            return OfficePngAnimationValidator.TryValidateAdditionalFrames(
                bytes, retainedPayloadBytes, cancellationToken);
        } catch (OperationCanceledException) {
            throw;
        } catch {
            return false;
        }
    }

    internal static bool TryValidateCompressedPayload(
        byte[] compressed,
        int width,
        int height,
        int bitDepth,
        int colorType,
        int interlaceMethod,
        byte[]? palette,
        CancellationToken cancellationToken = default) {
        try {
            if (compressed == null || compressed.Length < 6 ||
                !IsSupportedColorLayout(colorType, bitDepth, palette) ||
                !OfficeRasterGuards.TryEnsurePixelCount(width, height, out _)) {
                return false;
            }

            int bitsPerPixel = GetBitsPerPixel(colorType, bitDepth);
            int stride = OfficeRasterGuards.EnsureByteCount(
                (((long)width * bitsPerPixel) + 7L) / 8L,
                "PNG scanline dimensions exceed size limits.");
            int expectedScanlineBytes = interlaceMethod == 0
                ? OfficeRasterGuards.EnsureByteCount((long)(stride + 1) * height, "PNG decompressed data exceeds size limits.")
                : GetExpectedAdam7ScanlineBytes(width, height, bitsPerPixel);
            if (!IsDecodeWorkingSetWithinLimit(
                    compressed.LongLength,
                    compressedBufferBytes: 0L,
                    compressedCopyBytes: 0L,
                    width,
                    height,
                    stride,
                    expectedScanlineBytes,
                    palette?.LongLength ?? 0L,
                    transparencyBytes: 0L,
                    includeRgbaOutput: false)) return false;
            byte[] scanlines = OfficeZlibCodec.Decompress(
                compressed, expectedScanlineBytes, expectedScanlineBytes, cancellationToken);
            var payload = new PngPayload(
                width,
                height,
                bitDepth,
                colorType,
                interlaceMethod,
                Math.Max(1, (bitsPerPixel + 7) / 8),
                stride,
                palette,
                transparency: null,
                scanlines,
                scanlines.Length,
                pooled: false);
            return ValidatePayloadScanlines(payload, cancellationToken);
        } catch (OperationCanceledException) {
            throw;
        } catch {
            return false;
        }
    }

    private static bool ValidatePayloadScanlines(
        PngPayload payload,
        CancellationToken cancellationToken = default) {
        if (payload.InterlaceMethod == 1) return ValidateAdam7Scanlines(payload, cancellationToken);
        return ValidateScanlines(
                   payload, payload.Width, payload.Height, payload.Stride, 0, cancellationToken, out int consumed) &&
               consumed == payload.ScanlineByteCount;
    }

    internal static bool TryGetValidationWorkingSetBytes(
        int width,
        int height,
        int bitDepth,
        int colorType,
        int interlaceMethod,
        byte[]? palette,
        out long workingSetBytes) {
        workingSetBytes = 0L;
        try {
            if (!IsSupportedColorLayout(colorType, bitDepth, palette) ||
                !OfficeRasterGuards.TryEnsurePixelCount(width, height, out _)) return false;
            int bitsPerPixel = GetBitsPerPixel(colorType, bitDepth);
            long stride = (((long)width * bitsPerPixel) + 7L) / 8L;
            int expectedScanlineBytes = interlaceMethod == 0
                ? OfficeRasterGuards.EnsureByteCount((stride + 1L) * height, "PNG decompressed data exceeds size limits.")
                : GetExpectedAdam7ScanlineBytes(width, height, bitsPerPixel);
            workingSetBytes = checked(expectedScanlineBytes + stride * 2L);
            return workingSetBytes <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (Exception exception) when (
            exception is ArgumentException || exception is FormatException || exception is OverflowException) {
            return false;
        }
    }

    internal static bool TryGetProvenanceDecodeBudget(
        byte[] bytes,
        CancellationToken cancellationToken,
        int maximumChunks,
        long maximumTextBytes,
        out long decodedBytes,
        out long textBytes,
        out OfficePngContainerValidation containerValidation) {
        decodedBytes = 0;
        textBytes = 0;
        containerValidation = default;
        if (bytes == null || bytes.Length < 33) return false;
        for (int index = 0; index < Signature.Length; index++) {
            if (bytes[index] != Signature[index]) return false;
        }
        if (!OfficePngContainerValidator.TryValidate(
                bytes, cancellationToken, maximumChunks, maximumTextBytes, out int frameCount, out _, out textBytes) ||
            ReadBigEndianInt32(bytes, 8) != 13 ||
            bytes[12] != (byte)'I' || bytes[13] != (byte)'H' || bytes[14] != (byte)'D' || bytes[15] != (byte)'R') return false;
        int width = ReadBigEndianInt32(bytes, 16);
        int height = ReadBigEndianInt32(bytes, 20);
        int colorType = bytes[25];
        byte[]? palette = colorType == 3 ? new byte[3] : null;
        if (!TryGetValidationWorkingSetBytes(width, height, bytes[24], colorType, bytes[28], palette,
                out long perFrameBytes)) return false;
        try {
            // The default PNG image always has its own validation pass. An APNG
            // frame following IDAT is validated at its fcTL subrectangle size.
            decodedBytes = perFrameBytes;
            bool seenImageData = false;
            bool seenAnimationControl = false;
            int controlledFrames = 0;
            for (int offset = Signature.Length; offset + 12 <= bytes.Length;) {
                cancellationToken.ThrowIfCancellationRequested();
                int length = ReadBigEndianInt32(bytes, offset);
                int dataOffset = offset + 8;
                bool frameControl = bytes[offset + 4] == (byte)'f' && bytes[offset + 5] == (byte)'c' &&
                    bytes[offset + 6] == (byte)'T' && bytes[offset + 7] == (byte)'L';
                if (bytes[offset + 4] == (byte)'a' && bytes[offset + 5] == (byte)'c' &&
                    bytes[offset + 6] == (byte)'T' && bytes[offset + 7] == (byte)'L') seenAnimationControl = true;
                if (frameControl) {
                    if (length != 26) return false;
                    controlledFrames++;
                    if (seenImageData) {
                        int frameWidth = ReadBigEndianInt32(bytes, dataOffset + 4);
                        int frameHeight = ReadBigEndianInt32(bytes, dataOffset + 8);
                        if (!TryGetValidationWorkingSetBytes(frameWidth, frameHeight, bytes[24], colorType, bytes[28], palette,
                                out long frameBytes)) return false;
                        decodedBytes = checked(decodedBytes + frameBytes);
                    }
                }
                if (bytes[offset + 4] == (byte)'I' && bytes[offset + 5] == (byte)'D' &&
                    bytes[offset + 6] == (byte)'A' && bytes[offset + 7] == (byte)'T') seenImageData = true;
                offset = checked(offset + 12 + length);
            }
            if (seenAnimationControl && (controlledFrames != frameCount ||
                    !OfficePngAnimationValidator.TryValidateStructure(bytes, cancellationToken))) return false;
            containerValidation = OfficePngContainerValidation.ForValidated(bytes, frameCount);
            return true;
        } catch (OverflowException) {
            return false;
        }
    }

    private static bool ValidateAdam7Scanlines(PngPayload payload, CancellationToken cancellationToken) {
        int[] startX = { 0, 4, 0, 2, 0, 1, 0 };
        int[] startY = { 0, 0, 4, 0, 2, 0, 1 };
        int[] stepX = { 8, 8, 4, 4, 2, 2, 1 };
        int[] stepY = { 8, 8, 8, 4, 4, 2, 2 };
        int sourceOffset = 0;
        int bitsPerPixel = GetBitsPerPixel(payload.ColorType, payload.BitDepth);
        for (int pass = 0; pass < 7; pass++) {
            int passWidth = GetAdam7PassLength(payload.Width, startX[pass], stepX[pass]);
            int passHeight = GetAdam7PassLength(payload.Height, startY[pass], stepY[pass]);
            if (passWidth == 0 || passHeight == 0) continue;
            int stride = OfficeRasterGuards.EnsureByteCount(
                (((long)passWidth * bitsPerPixel) + 7L) / 8L,
                "PNG Adam7 scanline dimensions exceed size limits.");
            if (!ValidateScanlines(
                    payload, passWidth, passHeight, stride, sourceOffset, cancellationToken, out int consumed)) return false;
            sourceOffset = consumed;
        }
        return sourceOffset == payload.ScanlineByteCount;
    }

    private static bool ValidateScanlines(
        PngPayload payload,
        int width,
        int height,
        int stride,
        int sourceOffset,
        CancellationToken cancellationToken,
        out int consumed) {
        consumed = sourceOffset;
        if ((long)sourceOffset + ((long)stride + 1L) * height > payload.ScanlineByteCount) return false;
        cancellationToken.ThrowIfCancellationRequested();
        byte[] previous = new byte[stride];
        cancellationToken.ThrowIfCancellationRequested();
        byte[] current = new byte[stride];
        for (int y = 0; y < height; y++) {
            if ((y & 31) == 0) cancellationToken.ThrowIfCancellationRequested();
            int filter = payload.Scanlines[consumed++];
            CopyBytes(payload.Scanlines, consumed, current, 0, stride, cancellationToken);
            consumed += stride;
            Unfilter(current, previous, payload.BytesPerPixel, filter, cancellationToken);
            if (payload.ColorType == 3) {
                int paletteEntries = payload.Palette!.Length / 3;
                for (int x = 0; x < width; x++) {
                    if ((x & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    if (GetPackedSample(current, x, payload.BitDepth) >= paletteEntries) return false;
                }
            }

            byte[] temp = previous;
            previous = current;
            current = temp;
            ClearBytes(current, cancellationToken);
        }
        return true;
    }

    private static int GetAdam7PassLength(int total, int start, int step) =>
        total <= start ? 0 : (total - start + step - 1) / step;

    private static int GetExpectedAdam7ScanlineBytes(int width, int height, int bitsPerPixel) {
        int[] startX = { 0, 4, 0, 2, 0, 1, 0 };
        int[] startY = { 0, 0, 4, 0, 2, 0, 1 };
        int[] stepX = { 8, 8, 4, 4, 2, 2, 1 };
        int[] stepY = { 8, 8, 8, 4, 4, 2, 2 };
        long expected = 0L;
        for (int pass = 0; pass < 7; pass++) {
            int passWidth = GetAdam7PassLength(width, startX[pass], stepX[pass]);
            int passHeight = GetAdam7PassLength(height, startY[pass], stepY[pass]);
            if (passWidth == 0 || passHeight == 0) continue;
            long stride = (((long)passWidth * bitsPerPixel) + 7L) / 8L;
            expected += (stride + 1L) * passHeight;
        }
        return OfficeRasterGuards.EnsureByteCount(expected, "PNG decompressed Adam7 data exceeds size limits.");
    }

    private static bool TryReadPayload(
        byte[]? bytes,
        CancellationToken cancellationToken,
        bool includeRgbaOutput,
        long retainedManagedBytes,
        out PngPayload payload,
        OfficePngContainerValidation containerValidation = default) {
        payload = null!;
        if (bytes == null ||
            (!containerValidation.IsFor(bytes) &&
             !OfficePngContainerValidator.TryValidate(bytes, cancellationToken, out _, out _))) return false;
        cancellationToken.ThrowIfCancellationRequested();

        int width = 0;
        int height = 0;
        int bitDepth = 0;
        int colorType = 0;
        int compressionMethod = 0;
        int filterMethod = 0;
        int interlaceMethod = 0;
        byte[]? palette = null;
        byte[]? transparency = null;
        long compressedLength = 0L;
        int dataChunkCount = 0;
        int dataChunkOffset = 0;
        int offset = Signature.Length;
        while (offset + 12 <= bytes.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = ReadBigEndianInt32(bytes, offset);
            string type = Encoding.ASCII.GetString(bytes, offset + 4, 4);
            int dataOffset = offset + 8;
            if (type == "IHDR") {
                width = ReadBigEndianInt32(bytes, dataOffset);
                height = ReadBigEndianInt32(bytes, dataOffset + 4);
                bitDepth = bytes[dataOffset + 8];
                colorType = bytes[dataOffset + 9];
                compressionMethod = bytes[dataOffset + 10];
                filterMethod = bytes[dataOffset + 11];
                interlaceMethod = bytes[dataOffset + 12];
            } else if (type == "PLTE") {
                palette = new byte[OfficeRasterGuards.EnsureByteCount(length, "PNG palette exceeds size limits.")];
                Buffer.BlockCopy(bytes, dataOffset, palette, 0, length);
            } else if (type == "tRNS") {
                transparency = new byte[OfficeRasterGuards.EnsureByteCount(length, "PNG transparency data exceeds size limits.")];
                Buffer.BlockCopy(bytes, dataOffset, transparency, 0, length);
            } else if (type == "IDAT") {
                compressedLength = checked(compressedLength + length);
                if (length > 0) {
                    dataChunkCount++;
                    dataChunkOffset = dataOffset;
                }
            } else if (type == "IEND") {
                break;
            }
            offset += 12 + length;
        }

        if (width <= 0 || height <= 0 || compressionMethod != 0 || filterMethod != 0 || interlaceMethod > 1 ||
            !IsSupportedColorLayout(colorType, bitDepth, palette) ||
            !OfficeRasterGuards.TryEnsurePixelCount(width, height, out _)) {
            return false;
        }

        int bitsPerPixel = GetBitsPerPixel(colorType, bitDepth);
        int stride = OfficeRasterGuards.EnsureByteCount(
            (((long)width * bitsPerPixel) + 7L) / 8L,
            "PNG scanline dimensions exceed size limits.");
        int expectedScanlineBytes = interlaceMethod == 0
            ? OfficeRasterGuards.EnsureByteCount((long)(stride + 1) * height, "PNG decompressed data exceeds size limits.")
            : GetExpectedAdam7ScanlineBytes(width, height, bitsPerPixel);
        int compressedByteCount = OfficeRasterGuards.EnsureByteCount(
            compressedLength,
            "PNG compressed image data exceeds size limits.");
        if (compressedByteCount < 6) return false;
        if (!IsDecodeWorkingSetWithinLimit(
                bytes.LongLength,
                compressedByteCount,
                compressedCopyBytes: 0L,
                width,
                height,
                stride,
                expectedScanlineBytes,
                palette?.LongLength ?? 0L,
                transparency?.LongLength ?? 0L,
                includeRgbaOutput,
                retainedManagedBytes)) return false;
        byte[] scanlines;
        bool pooled = false;
#if NET8_0_OR_GREATER
        // One IDAT chunk is already contiguous. Scanlines are only read while decoding, so their buffer is borrowed, unless
        // the image is so large that a rented buffer's spare room would matter to the working-set limit.
        bool rented = expectedScanlineBytes <= MaximumPooledScanlineBytes;
        scanlines = rented
            ? System.Buffers.ArrayPool<byte>.Shared.Rent(expectedScanlineBytes)
            : GC.AllocateUninitializedArray<byte>(expectedScanlineBytes);
        bool inflated = false;
        try {
            byte[] stream = dataChunkCount == 1 ? bytes : JoinImageData(bytes, compressedByteCount, cancellationToken);
            inflated = OfficeZlibCodec.TryDecompressExact(stream, dataChunkCount == 1 ? dataChunkOffset : 0, compressedByteCount,
                scanlines, expectedScanlineBytes, cancellationToken);
        } finally {
            if (rented && !inflated) System.Buffers.ArrayPool<byte>.Shared.Return(scanlines);
        }
        if (!inflated) return false;
        pooled = rented;
#else
        scanlines = OfficeZlibCodec.Decompress(
            JoinImageData(bytes, compressedByteCount, cancellationToken), expectedScanlineBytes, expectedScanlineBytes, cancellationToken);
#endif
        payload = new PngPayload(
            width,
            height,
            bitDepth,
            colorType,
            interlaceMethod,
            Math.Max(1, (bitsPerPixel + 7) / 8),
            stride,
            palette,
            transparency,
            scanlines,
            expectedScanlineBytes,
            pooled);
        return true;
    }

    private static byte[] JoinImageData(byte[] bytes, int byteCount, CancellationToken cancellationToken) {
        var joined = new byte[byteCount];
        int written = 0;
        int offset = Signature.Length;
        while (offset + 12 <= bytes.Length && written < byteCount) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = ReadBigEndianInt32(bytes, offset);
            if (bytes[offset + 4] == (byte)'I' && bytes[offset + 5] == (byte)'D' &&
                bytes[offset + 6] == (byte)'A' && bytes[offset + 7] == (byte)'T') {
                CopyBytes(bytes, offset + 8, joined, written, length, cancellationToken);
                written += length;
            }
            offset += 12 + length;
        }
        return joined;
    }

    internal static bool IsDecodeWorkingSetWithinLimit(
        long encodedBytes,
        long compressedBufferBytes,
        long compressedCopyBytes,
        int width,
        int height,
        int stride,
        long scanlineBytes,
        long paletteBytes,
        long transparencyBytes,
        bool includeRgbaOutput,
        long retainedManagedBytes = 0L) {
        if (encodedBytes < 0L || compressedBufferBytes < 0L || compressedCopyBytes < 0L ||
            width < 1 || height < 1 || stride < 1 || scanlineBytes < 0L ||
            paletteBytes < 0L || transparencyBytes < 0L || retainedManagedBytes < 0L) return false;
        try {
            long metadataBytes = checked(paletteBytes + transparencyBytes + 64L * 1024L);
            long payloadPeakBytes = checked(
                encodedBytes + compressedBufferBytes + compressedCopyBytes + scanlineBytes + metadataBytes +
                retainedManagedBytes);
            long outputBytes = includeRgbaOutput ? checked((long)width * height * 4L) : 0L;
            long decodePeakBytes = checked(
                encodedBytes + scanlineBytes + outputBytes + stride * 2L + metadataBytes + retainedManagedBytes);
            return Math.Max(payloadPeakBytes, decodePeakBytes) <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    private sealed class PngPayload : IDisposable {
        private readonly bool _pooled;

        internal PngPayload(
            int width,
            int height,
            int bitDepth,
            int colorType,
            int interlaceMethod,
            int bytesPerPixel,
            int stride,
            byte[]? palette,
            byte[]? transparency,
            byte[] scanlines,
            int scanlineByteCount,
            bool pooled) {
            Width = width;
            Height = height;
            BitDepth = bitDepth;
            ColorType = colorType;
            InterlaceMethod = interlaceMethod;
            BytesPerPixel = bytesPerPixel;
            Stride = stride;
            Palette = palette;
            Transparency = transparency;
            Scanlines = scanlines;
            ScanlineByteCount = scanlineByteCount;
            _pooled = pooled;
        }

        internal int Width { get; }
        internal int Height { get; }
        internal int BitDepth { get; }
        internal int ColorType { get; }
        internal int InterlaceMethod { get; }
        internal int BytesPerPixel { get; }
        internal int Stride { get; }
        internal byte[]? Palette { get; }
        internal byte[]? Transparency { get; }
        /// <summary>The inflated rows. A borrowed buffer may be longer than <see cref="ScanlineByteCount"/>.</summary>
        internal byte[] Scanlines { get; private set; }
        internal int ScanlineByteCount { get; }

        public void Dispose() {
            byte[] scanlines = Scanlines;
            Scanlines = Array.Empty<byte>();
#if NET8_0_OR_GREATER
            if (_pooled && scanlines.Length > 0) System.Buffers.ArrayPool<byte>.Shared.Return(scanlines);
#endif
        }
    }

    private static bool IsSupportedColorLayout(int colorType, int bitDepth, byte[]? palette) {
        switch (colorType) {
            case 0:
                return bitDepth == 1 || bitDepth == 2 || bitDepth == 4 || bitDepth == 8 || bitDepth == 16;
            case 2:
            case 4:
            case 6:
                return bitDepth == 8 || bitDepth == 16;
            case 3:
                return (bitDepth == 1 || bitDepth == 2 || bitDepth == 4 || bitDepth == 8) &&
                       palette != null &&
                       palette.Length >= 3 &&
                       palette.Length % 3 == 0;
            default:
                return false;
        }
    }

    private static int GetBitsPerPixel(int colorType, int bitDepth) {
        switch (colorType) {
            case 0:
            case 3:
                return bitDepth;
            case 2:
                return bitDepth * 3;
            case 4:
                return bitDepth * 2;
            case 6:
                return bitDepth * 4;
            default:
                throw new InvalidDataException("Unsupported PNG color type.");
        }
    }

    private static int ReadBigEndianInt32(byte[] bytes, int offset) =>
        (bytes[offset] << 24) | (bytes[offset + 1] << 16) | (bytes[offset + 2] << 8) | bytes[offset + 3];

    /// <summary>Adds bytes to others modulo 256, as rows filtered with PNG "Up" need.</summary>
    internal static void AddBytes(byte[] target, int targetOffset, byte[] values, int valuesOffset, int count) {
        int i = 0;
#if NET8_0_OR_GREATER
        for (; i <= count - System.Numerics.Vector<byte>.Count; i += System.Numerics.Vector<byte>.Count) {
            (new System.Numerics.Vector<byte>(target, targetOffset + i) + new System.Numerics.Vector<byte>(values, valuesOffset + i))
                .CopyTo(target, targetOffset + i);
        }
#endif
        for (; i < count; i++) target[targetOffset + i] = unchecked((byte)(target[targetOffset + i] + values[valuesOffset + i]));
    }

    internal static void Unfilter(
        byte[] current,
        byte[] previous,
        int bytesPerPixel,
        int filter,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
#if NET8_0_OR_GREATER
        if (bytesPerPixel == 3 && filter == 3 && current.Length >= 64
            && current.Length % 3 == 0 && previous.Length >= current.Length
            && System.Runtime.Intrinsics.X86.Sse2.IsSupported) {
            UnfilterRgbAverage(current, previous, cancellationToken);
            return;
        }
#endif
        switch (filter) {
            case 0:
                return;
            case 1:
                for (int index = bytesPerPixel; index < current.Length; index++) {
                    if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    current[index] = unchecked((byte)(current[index] + current[index - bytesPerPixel]));
                }
                return;
            case 2:
                for (int index = 0; index < current.Length; index += 4096) {
                    cancellationToken.ThrowIfCancellationRequested();
                    AddBytes(current, index, previous, index, Math.Min(4096, current.Length - index));
                }
                return;
            case 3:
                int prefixLength = Math.Min(bytesPerPixel, current.Length);
                for (int index = 0; index < prefixLength; index++) {
                    current[index] = unchecked((byte)(current[index] + (previous[index] / 2)));
                }
                for (int index = bytesPerPixel; index < current.Length; index++) {
                    if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    current[index] = unchecked((byte)(current[index] + ((current[index - bytesPerPixel] + previous[index]) / 2)));
                }
                return;
            case 4:
                int firstPixelBytes = Math.Min(bytesPerPixel, current.Length);
                for (int index = 0; index < firstPixelBytes; index++) {
                    current[index] = unchecked((byte)(current[index] + previous[index]));
                }
                for (int index = bytesPerPixel; index < current.Length; index++) {
                    if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    current[index] = unchecked((byte)(current[index] + Paeth(
                        current[index - bytesPerPixel],
                        previous[index],
                        previous[index - bytesPerPixel])));
                }
                return;
            default:
                throw new InvalidDataException("Unsupported PNG filter.");
        }
    }

    internal static void CopyBytes(
        byte[] source,
        int sourceOffset,
        byte[] destination,
        int destinationOffset,
        int count,
        CancellationToken cancellationToken) {
        const int copyChunkBytes = 64 * 1024;
        int remaining = count;
        while (remaining > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            int copy = Math.Min(remaining, copyChunkBytes);
            Buffer.BlockCopy(source, sourceOffset, destination, destinationOffset, copy);
            sourceOffset += copy;
            destinationOffset += copy;
            remaining -= copy;
        }
    }

    internal static void ClearBytes(byte[] bytes, CancellationToken cancellationToken) {
        const int clearChunkBytes = 64 * 1024;
        for (int offset = 0; offset < bytes.Length; offset += clearChunkBytes) {
            cancellationToken.ThrowIfCancellationRequested();
            Array.Clear(bytes, offset, Math.Min(clearChunkBytes, bytes.Length - offset));
        }
    }

    private static int Paeth(int left, int up, int upLeft) {
        int p = left + up - upLeft;
        int pa = Math.Abs(p - left);
        int pb = Math.Abs(p - up);
        int pc = Math.Abs(p - upLeft);
        if (pa <= pb && pa <= pc) return left;
        return pb <= pc ? up : upLeft;
    }
}
