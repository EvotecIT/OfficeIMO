namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-free GIF decoder with explicit composited-frame selection.
/// </summary>
internal static class OfficeGifReader {
    /// <summary>
    /// Attempts to decode the first GIF image frame into an RGBA raster buffer.
    /// </summary>
    public static bool TryDecode(byte[]? bytes, out OfficeRasterImage? image) =>
        TryDecodeFrame(bytes, 0, out image, out _);

    /// <summary>
    /// Attempts to decode one zero-based composited GIF frame and reports the total frame count.
    /// </summary>
    public static bool TryDecodeFrame(byte[]? bytes, int frameIndex, out OfficeRasterImage? image, out int frameCount) {
        return TryDecodeFrame(bytes, frameIndex, CancellationToken.None, out image, out frameCount);
    }

    internal static bool TryDecodeFrame(
        byte[]? bytes,
        int frameIndex,
        CancellationToken cancellationToken,
        out OfficeRasterImage? image,
        out int frameCount) =>
        TryDecodeFrame(
            bytes, frameIndex, cancellationToken, retainedManagedBytes: 0L, out image, out frameCount);

    internal static bool TryDecodeFrame(
        byte[]? bytes,
        int frameIndex,
        CancellationToken cancellationToken,
        long retainedManagedBytes,
        out OfficeRasterImage? image,
        out int frameCount) {
        bool success = TryDecodeFrameCore(
            bytes, frameIndex, validateAllFrames: false, cancellationToken,
            retainedManagedBytes, out image, out frameCount);
        if (!success) image = null;
        return success;
    }

    /// <summary>Composes every frame in one pass, keeping one canvas per frame in <paramref name="sequence"/>.</summary>
    internal static bool TryDecodeAllFrames(
        byte[] bytes,
        OfficeRasterImage[] sequence,
        CancellationToken cancellationToken,
        long retainedManagedBytes) =>
        TryDecodeFrameCore(
            bytes, sequence.Length - 1, validateAllFrames: false, cancellationToken,
            retainedManagedBytes, out _, out int frameCount, sequence) &&
        frameCount == sequence.Length;

    /// <summary>Validates every GIF frame payload while avoiding persistent frame output.</summary>
    internal static bool TryValidateAllFrames(byte[]? bytes) =>
        TryValidateAllFrames(bytes, CancellationToken.None);

    /// <summary>Validates every GIF frame payload while avoiding persistent frame output.</summary>
    internal static bool TryValidateAllFrames(byte[]? bytes, CancellationToken cancellationToken) =>
        TryDecodeFrameCore(
            bytes, frameIndex: 0, validateAllFrames: true, cancellationToken,
            retainedManagedBytes: 0L, out _, out _);

    private static bool TryDecodeFrameCore(
        byte[]? bytes,
        int frameIndex,
        bool validateAllFrames,
        CancellationToken cancellationToken,
        long retainedManagedBytes,
        out OfficeRasterImage? image,
        out int frameCount,
        OfficeRasterImage[]? sequence = null) {
        image = null;
        frameCount = 0;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (frameIndex < 0) return false;
            if (bytes == null || bytes.Length < 13 ||
                bytes[0] != (byte)'G' || bytes[1] != (byte)'I' || bytes[2] != (byte)'F') {
                return false;
            }
            OfficeRasterGuards.EnsurePayloadWithinLimits(bytes.Length, "GIF payload exceeds size limits.");

            string signature = GetAscii(bytes, 0, 6);
            if (signature != "GIF87a" && signature != "GIF89a") {
                return false;
            }

            int width = ReadUInt16LittleEndian(bytes, 6);
            int height = ReadUInt16LittleEndian(bytes, 8);
            if (width <= 0 || height <= 0) {
                return false;
            }
            if (!OfficeRasterGuards.TryEnsurePixelCount(width, height, out _)) return false;

            int offset = 13;
            OfficeColor[]? globalColorTable = null;
            byte packed = bytes[10];
            int backgroundColorIndex = bytes[11];
            if ((packed & 0x80) != 0) {
                int colorCount = 1 << ((packed & 0x07) + 1);
                if (!TryReadColorTable(bytes, ref offset, colorCount, out globalColorTable)) {
                    return false;
                }
            }
            // Encoders that trim the color table can leave the background index beyond it. It then names no color,
            // and the canvas starts transparent.
            if (validateAllFrames && globalColorTable == null && backgroundColorIndex != 0) {
                return false;
            }

            OfficeColor backgroundColor = default;
            OfficeRasterImage? canvas = null;
            int transparentIndex = -1;
            int disposalMethod = 0;
            bool hasPendingGraphicControl = false;
            FrameRectangle previousFrame = default;
            int previousDisposalMethod = 0;
            OfficeRasterImage? restoreCanvas = null;
            long decodedFramePixels = 0;
            while (offset < bytes.Length) {
                cancellationToken.ThrowIfCancellationRequested();
                byte marker = bytes[offset++];
                if (marker == 0x3B) {
                    return offset == bytes.Length && (validateAllFrames
                        ? frameCount > 0 && !hasPendingGraphicControl && offset == bytes.Length
                        : image != null);
                }

                if (marker == 0x21) {
                    if (offset >= bytes.Length) {
                        return false;
                    }
                    // GIF87a encoders wrote extension blocks before GIF89a defined them, and decoders read them alike.
                    byte label = bytes[offset++];
                    if (label == 0xF9) {
                        if (!TryReadGraphicControlExtension(
                            bytes,
                            ref offset,
                            out transparentIndex,
                            out disposalMethod,
                            out bool hasReservedBits)) {
                            return false;
                        }
                        if (validateAllFrames && (hasReservedBits || disposalMethod > 3)) {
                            return false;
                        }
                        if (validateAllFrames && hasPendingGraphicControl) return false;
                        hasPendingGraphicControl = true;
                    } else if (validateAllFrames && label == 0xFF) {
                        if (!TryReadFixedHeaderExtension(
                                bytes, ref offset, expectedHeaderLength: 11, cancellationToken)) return false;
                    } else if (label == 0x01) {
                        // Plain Text Extensions are rendering blocks. This decoder does not render them,
                        // so accepting the container would silently discard visible or timed content.
                        return false;
                    } else if (!SkipSubBlocks(bytes, ref offset, cancellationToken)) {
                        return false;
                    }

                    continue;
                }

                if (marker != 0x2C) {
                    return false;
                }

                if (validateAllFrames) {
                    if (!TryValidateImageFrame(
                        bytes,
                        ref offset,
                        width,
                        height,
                        globalColorTable,
                        transparentIndex,
                        ref decodedFramePixels,
                        cancellationToken)) {
                        return false;
                    }
                } else if (frameCount <= frameIndex) {
                    if (canvas == null) {
                        backgroundColor = ResolveCanvasBackground(globalColorTable, backgroundColorIndex, transparentIndex);
                        long canvasBytes = checked((long)width * height * 4L);
                        if (bytes.LongLength + canvasBytes + retainedManagedBytes + 64L * 1024L >
                            OfficeRasterGuards.MaxDecodedBytes) {
                            return false;
                        }
                        cancellationToken.ThrowIfCancellationRequested();
                        canvas = new OfficeRasterImage(width, height, backgroundColor);
                        cancellationToken.ThrowIfCancellationRequested();
                    }
                    ApplyDisposal(
                        canvas, previousFrame, previousDisposalMethod, backgroundColor, restoreCanvas, cancellationToken);
                    cancellationToken.ThrowIfCancellationRequested();
                    bool requiresRestore = disposalMethod == 3 && frameCount < frameIndex;
                    long retainedCanvasBytes = canvas.PixelBuffer.LongLength * (requiresRestore ? 2L : 1L);
                    if (bytes.LongLength + retainedCanvasBytes + retainedManagedBytes + 64L * 1024L >
                        OfficeRasterGuards.MaxDecodedBytes) return false;
                    restoreCanvas = requiresRestore
                        ? OfficeRasterImage.FromRgba32(canvas.Width, canvas.Height, canvas.PixelBuffer)
                        : null;
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!TryReadImageFrame(
                        bytes,
                        ref offset,
                        width,
                        height,
                        globalColorTable,
                        transparentIndex,
                        canvas,
                        restoreCanvas,
                        ref decodedFramePixels,
                        cancellationToken,
                        retainedManagedBytes,
                        out FrameRectangle frame)) {
                        return false;
                    }

                    if (frameCount == frameIndex) {
                        cancellationToken.ThrowIfCancellationRequested();
                        image = canvas;
                        if (sequence != null) sequence[frameCount] = canvas;
                    } else if (sequence != null) {
                        retainedManagedBytes = checked(retainedManagedBytes + canvas.PixelBuffer.LongLength + 64L);
                        if (bytes.LongLength + retainedCanvasBytes + retainedManagedBytes + 64L * 1024L >
                            OfficeRasterGuards.MaxDecodedBytes) return false;
                        sequence[frameCount] = canvas.Clone();
                    }
                    previousFrame = frame;
                    previousDisposalMethod = disposalMethod;
                } else if (!TrySkipImageFrame(
                    bytes,
                    ref offset,
                    width,
                    height,
                    globalColorTable != null,
                    cancellationToken)) {
                    return false;
                }
                frameCount++;
                transparentIndex = -1;
                disposalMethod = 0;
                hasPendingGraphicControl = false;
            }

            return false;
        } catch (OperationCanceledException) {
            image = null;
            frameCount = 0;
            throw;
        } catch {
            image = null;
            frameCount = 0;
            return false;
        }
    }

    private static bool TryReadFixedHeaderExtension(
        byte[] bytes,
        ref int offset,
        int expectedHeaderLength,
        CancellationToken cancellationToken) {
        if (offset >= bytes.Length || bytes[offset++] != expectedHeaderLength ||
            offset > bytes.Length - expectedHeaderLength) {
            return false;
        }

        offset += expectedHeaderLength;
        return SkipSubBlocks(bytes, ref offset, cancellationToken);
    }

    private static bool TryReadImageFrame(
        byte[] bytes,
        ref int offset,
        int canvasWidth,
        int canvasHeight,
        OfficeColor[]? globalColorTable,
        int transparentIndex,
        OfficeRasterImage canvas,
        OfficeRasterImage? restoreCanvas,
        ref long decodedFramePixels,
        CancellationToken cancellationToken,
        long retainedManagedBytes,
        out FrameRectangle frame) {
        frame = default;
        if (offset + 9 > bytes.Length) {
            return false;
        }

        int left = ReadUInt16LittleEndian(bytes, offset);
        int top = ReadUInt16LittleEndian(bytes, offset + 2);
        int width = ReadUInt16LittleEndian(bytes, offset + 4);
        int height = ReadUInt16LittleEndian(bytes, offset + 6);
        byte packed = bytes[offset + 8];
        offset += 9;
        if (width <= 0 || height <= 0 || left < 0 || top < 0 ||
            left + width > canvasWidth || top + height > canvasHeight) {
            return false;
        }
        if (!OfficeRasterGuards.TryEnsurePixelCount(width, height, out int framePixels)) return false;
        if (decodedFramePixels > OfficeRasterGuards.MaxPixels - framePixels) return false;
        decodedFramePixels += framePixels;

        OfficeColor[]? colorTable = globalColorTable;
        if ((packed & 0x80) != 0) {
            int colorCount = 1 << ((packed & 0x07) + 1);
            if (!TryReadColorTable(bytes, ref offset, colorCount, out colorTable)) {
                return false;
            }
        }

        if (colorTable == null || colorTable.Length == 0 || offset >= bytes.Length) {
            return false;
        }

        int minimumCodeSize = bytes[offset++];
        if (minimumCodeSize < 2 || minimumCodeSize > 8) {
            return false;
        }

        if (!TryMeasureSubBlockBytes(bytes, offset, cancellationToken, out int lzwLength, out _) ||
            !IsDecodeWorkingSetWithinLimit(
                bytes.LongLength,
                canvas.PixelBuffer.LongLength,
                restoreCanvas?.PixelBuffer.LongLength ?? 0L,
                lzwLength,
                framePixels,
                colorTable.Length,
                retainedManagedBytes)) {
            return false;
        }

        if (!TryReadSubBlockBytes(bytes, ref offset, cancellationToken, out byte[] lzwBytes) ||
            !TryDecodeLzw(lzwBytes, minimumCodeSize, framePixels, requireCompleteStream: false,
                rejectTrailingBytes: false, colorTable.Length, transparentIndex, cancellationToken, out byte[] indices)) {
            return false;
        }

        bool interlaced = (packed & 0x40) != 0;
        int sourceIndex = 0;
        foreach (int row in EnumerateRows(height, interlaced)) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++) {
                if (sourceIndex >= indices.Length) {
                    return false;
                }

                int colorIndex = indices[sourceIndex++];
                if (colorIndex == transparentIndex) {
                    continue;
                }
                if (colorIndex >= colorTable.Length) {
                    return false;
                }

                canvas.SetPixel(left + x, top + row, colorTable[colorIndex]);
            }
        }

        frame = new FrameRectangle(left, top, width, height);
        return true;
    }

    private static bool TryValidateImageFrame(
        byte[] bytes,
        ref int offset,
        int canvasWidth,
        int canvasHeight,
        OfficeColor[]? globalColorTable,
        int transparentIndex,
        ref long decodedFramePixels,
        CancellationToken cancellationToken) {
        if (offset + 9 > bytes.Length) return false;

        int left = ReadUInt16LittleEndian(bytes, offset);
        int top = ReadUInt16LittleEndian(bytes, offset + 2);
        int width = ReadUInt16LittleEndian(bytes, offset + 4);
        int height = ReadUInt16LittleEndian(bytes, offset + 6);
        byte packed = bytes[offset + 8];
        offset += 9;
        if ((packed & 0x18) != 0 || width <= 0 || height <= 0 ||
            (long)left + width > canvasWidth || (long)top + height > canvasHeight ||
            !OfficeRasterGuards.TryEnsurePixelCount(width, height, out int framePixels)) {
            return false;
        }
        // Frames of a long animation beyond the limit are checked without decoding them.
        bool checkPixels = decodedFramePixels <= OfficeRasterGuards.MaxPixels - framePixels;
        if (checkPixels) decodedFramePixels += framePixels;

        int colorCount = globalColorTable?.Length ?? 0;
        if ((packed & 0x80) != 0) {
            colorCount = 1 << ((packed & 0x07) + 1);
            int colorBytes = colorCount * 3;
            if (offset > bytes.Length - colorBytes) return false;
            offset += colorBytes;
        }
        if (colorCount == 0 || offset >= bytes.Length) return false;

        int minimumCodeSize = bytes[offset++];
        if (!checkPixels) return minimumCodeSize is >= 2 and <= 8 && SkipSubBlocks(bytes, ref offset, cancellationToken);
        return TryValidateImageData(
            bytes,
            ref offset,
            minimumCodeSize,
            framePixels,
            colorCount,
            transparentIndex,
            rejectTrailingLzwBytes: true,
            cancellationToken);
    }

    /// <summary>Validates one GIF image-data payload and advances past its sub-block terminator.</summary>
    /// <remarks>Common encoders trim the color table and use an index beyond it for transparent pixels, so that index needs no color.</remarks>
    internal static bool TryValidateImageData(
        byte[] bytes,
        ref int offset,
        int minimumCodeSize,
        int framePixels,
        int colorCount,
        int transparentIndex,
        bool rejectTrailingLzwBytes,
        CancellationToken cancellationToken,
        long retainedManagedBytes = 0L) {
        if (minimumCodeSize < 2 || minimumCodeSize > 8 || framePixels < 1 || colorCount < 1 ||
            !TryMeasureSubBlockBytes(bytes, offset, cancellationToken, out int lzwLength, out _) ||
            !IsDecodeWorkingSetWithinLimit(
                bytes.LongLength, 0L, 0L, lzwLength, framePixels, colorCount,
                retainedManagedBytes)) {
            return false;
        }

        return TryReadSubBlockBytes(bytes, ref offset, cancellationToken, out byte[] lzwBytes) &&
               TryDecodeLzw(lzwBytes, minimumCodeSize, framePixels, requireCompleteStream: true,
                   rejectTrailingLzwBytes, colorCount, transparentIndex, cancellationToken, out _);
    }

    private static bool TrySkipImageFrame(
        byte[] bytes,
        ref int offset,
        int canvasWidth,
        int canvasHeight,
        bool hasGlobalColorTable,
        CancellationToken cancellationToken) {
        if (offset + 9 > bytes.Length) return false;

        int left = ReadUInt16LittleEndian(bytes, offset);
        int top = ReadUInt16LittleEndian(bytes, offset + 2);
        int width = ReadUInt16LittleEndian(bytes, offset + 4);
        int height = ReadUInt16LittleEndian(bytes, offset + 6);
        byte packed = bytes[offset + 8];
        offset += 9;
        if (width <= 0 || height <= 0 || left + width > canvasWidth || top + height > canvasHeight ||
            !OfficeRasterGuards.TryEnsurePixelCount(width, height, out _)) {
            return false;
        }

        bool hasColorTable = hasGlobalColorTable;
        if ((packed & 0x80) != 0) {
            int colorCount = 1 << ((packed & 0x07) + 1);
            int colorBytes = colorCount * 3;
            if (offset + colorBytes > bytes.Length) return false;
            offset += colorBytes;
            hasColorTable = true;
        }

        if (!hasColorTable || offset >= bytes.Length) return false;
        int minimumCodeSize = bytes[offset++];
        return minimumCodeSize >= 2 && minimumCodeSize <= 8 &&
               SkipSubBlocks(bytes, ref offset, cancellationToken);
    }

    private static void ApplyDisposal(
        OfficeRasterImage canvas,
        FrameRectangle frame,
        int disposalMethod,
        OfficeColor backgroundColor,
        OfficeRasterImage? restoreCanvas,
        CancellationToken cancellationToken) {
        if (frame.Width <= 0 || frame.Height <= 0) return;
        if (disposalMethod == 2) {
            for (int y = frame.Top; y < frame.Top + frame.Height; y++) {
                cancellationToken.ThrowIfCancellationRequested();
                for (int x = frame.Left; x < frame.Left + frame.Width; x++) {
                    canvas.SetPixel(x, y, backgroundColor);
                }
            }
        } else if (disposalMethod == 3 && restoreCanvas != null) {
            Buffer.BlockCopy(restoreCanvas.PixelBuffer, 0, canvas.PixelBuffer, 0, canvas.PixelBuffer.Length);
        }
    }

    /// <summary>The color of the canvas before the first frame and where a frame is cleared to the background.</summary>
    /// <remarks>Encoders leave the background at the first color. A picture with a transparent color shows what is behind it, never that color.</remarks>
    internal static OfficeColor ResolveCanvasBackground(OfficeColor[]? globalColorTable, int backgroundColorIndex, int transparentIndex) {
        if (globalColorTable == null ||
            backgroundColorIndex < 0 ||
            backgroundColorIndex >= globalColorTable.Length ||
            transparentIndex >= 0) {
            return OfficeColor.Transparent;
        }

        return globalColorTable[backgroundColorIndex];
    }

    private static bool TryDecodeLzw(
        byte[] data,
        int minimumCodeSize,
        int expectedPixelCount,
        bool requireCompleteStream,
        bool rejectTrailingBytes,
        int colorCount,
        int transparentIndex,
        CancellationToken cancellationToken,
        out byte[] indices) {
        indices = Array.Empty<byte>();
        int clearCode = 1 << minimumCodeSize;
        int endCode = clearCode + 1;
        var output = requireCompleteStream ? null : new byte[expectedPixelCount];
        var prefixes = new int[4096];
        var suffixes = new byte[4096];
        var stack = new byte[4096];
        var reader = new LzwBitReader(data);
        int codeSize = minimumCodeSize + 1;
        int previousCode = -1;
        int nextCode = endCode + 1;
        int outputCount = 0;

        void ResetDictionary() {
            for (int i = 0; i < clearCode; i++) {
                prefixes[i] = -1;
                suffixes[i] = (byte)i;
            }
            nextCode = endCode + 1;
            codeSize = minimumCodeSize + 1;
            previousCode = -1;
        }

        ResetDictionary();
        bool sawEndCode = false;
        bool requiresInitialClearCode = true;
        int codeCount = 0;
        while (requireCompleteStream || outputCount < expectedPixelCount) {
            if ((codeCount++ & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            int code = reader.ReadBits(codeSize);
            if (code < 0) {
                return false;
            }

            if (requiresInitialClearCode) {
                if (code != clearCode) return false;
                requiresInitialClearCode = false;
            }

            if (code == clearCode) {
                ResetDictionary();
                continue;
            }

            if (code == endCode) {
                sawEndCode = true;
                break;
            }

            int originalCode = code;
            int stackCount = 0;
            bool appendFirstCharacter = code == nextCode && previousCode >= 0;
            if (appendFirstCharacter) {
                code = previousCode;
            }
            if (code < 0 || code >= nextCode) return false;
            while (code >= clearCode) {
                if (stackCount >= stack.Length) return false;
                stack[stackCount++] = suffixes[code];
                code = prefixes[code];
            }
            if (code < 0 || code >= clearCode || stackCount >= stack.Length) return false;
            stack[stackCount++] = suffixes[code];

            byte firstCharacter = stack[stackCount - 1];
            int entryLength = stackCount + (appendFirstCharacter ? 1 : 0);
            if (outputCount > expectedPixelCount - entryLength) return false;
            for (int index = stackCount - 1; index >= 0; index--) {
                byte value = stack[index];
                if (value >= colorCount && value != transparentIndex) return false;
                if (output != null) output[outputCount] = value;
                outputCount++;
            }
            if (appendFirstCharacter) {
                if (firstCharacter >= colorCount && firstCharacter != transparentIndex) return false;
                if (output != null) output[outputCount] = firstCharacter;
                outputCount++;
            }

            if (previousCode >= 0 && nextCode < 4096) {
                prefixes[nextCode] = previousCode;
                suffixes[nextCode] = firstCharacter;
                nextCode++;
                if (nextCode == (1 << codeSize) && codeSize < 12) {
                    codeSize++;
                }
            }

            previousCode = originalCode;
        }

        if (requireCompleteStream &&
                (!sawEndCode || outputCount != expectedPixelCount ||
                 rejectTrailingBytes && !reader.HasNoTrailingBytes) ||
            !requireCompleteStream && outputCount < expectedPixelCount) {
            return false;
        }

        if (output != null) indices = output;
        return true;
    }

    private static bool TryReadGraphicControlExtension(
        byte[] bytes,
        ref int offset,
        out int transparentIndex,
        out int disposalMethod,
        out bool hasReservedBits) {
        transparentIndex = -1;
        disposalMethod = 0;
        hasReservedBits = false;
        if (offset >= bytes.Length) {
            return false;
        }

        int blockSize = bytes[offset++];
        if (blockSize != 4 || offset + 5 > bytes.Length) {
            return false;
        }

        byte packed = bytes[offset];
        byte index = bytes[offset + 3];
        offset += 4;
        if (bytes[offset++] != 0) {
            return false;
        }

        if ((packed & 0x01) != 0) {
            transparentIndex = index;
        }

        disposalMethod = (packed >> 2) & 0x07;
        hasReservedBits = (packed & 0xE0) != 0;

        return true;
    }

    private static bool TryReadColorTable(byte[] bytes, ref int offset, int colorCount, out OfficeColor[]? colors) {
        colors = null;
        if (colorCount <= 0 || offset + (colorCount * 3) > bytes.Length) {
            return false;
        }

        colors = new OfficeColor[colorCount];
        for (int i = 0; i < colorCount; i++) {
            colors[i] = OfficeColor.FromRgb(bytes[offset], bytes[offset + 1], bytes[offset + 2]);
            offset += 3;
        }

        return true;
    }

    private static bool TryReadSubBlockBytes(byte[] bytes, ref int offset, out byte[] data) =>
        TryReadSubBlockBytes(bytes, ref offset, CancellationToken.None, out data);

    private static bool TryReadSubBlockBytes(
        byte[] bytes,
        ref int offset,
        CancellationToken cancellationToken,
        out byte[] data) {
        data = Array.Empty<byte>();
        if (!TryMeasureSubBlockBytes(
                bytes, offset, cancellationToken, out int length, out int endOffset)) return false;
        data = new byte[length];
        int sourceOffset = offset;
        int destinationOffset = 0;
        while (sourceOffset < endOffset) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = bytes[sourceOffset++];
            if (count == 0) {
                offset = sourceOffset;
                return true;
            }
            Buffer.BlockCopy(bytes, sourceOffset, data, destinationOffset, count);
            sourceOffset += count;
            destinationOffset += count;
        }
        return false;
    }

    private static bool TryMeasureSubBlockBytes(
        byte[] bytes,
        int offset,
        CancellationToken cancellationToken,
        out int length,
        out int endOffset) {
        length = 0;
        endOffset = offset;
        int blockCount = 0;
        while (endOffset < bytes.Length) {
            if ((blockCount++ & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            int count = bytes[endOffset++];
            if (count == 0) return true;
            if (endOffset > bytes.Length - count || length > int.MaxValue - count) return false;
            length += count;
            endOffset += count;
        }
        return false;
    }

    private static bool IsDecodeWorkingSetWithinLimit(
        long encodedBytes,
        long canvasBytes,
        long restoreBytes,
        int lzwBytes,
        int framePixels,
        int colorCount,
        long retainedManagedBytes = 0L) {
        if (retainedManagedBytes < 0L) return false;
        const long dictionaryBytes = 4096L * (sizeof(int) + sizeof(byte) + sizeof(byte));
        long peakBytes = checked(
            encodedBytes + canvasBytes + restoreBytes + lzwBytes + framePixels +
            colorCount * 4L + dictionaryBytes + retainedManagedBytes + 64L * 1024L);
        return peakBytes <= OfficeRasterGuards.MaxDecodedBytes;
    }

    private static bool SkipSubBlocks(byte[] bytes, ref int offset) =>
        SkipSubBlocks(bytes, ref offset, CancellationToken.None);

    private static bool SkipSubBlocks(
        byte[] bytes,
        ref int offset,
        CancellationToken cancellationToken) {
        while (offset < bytes.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = bytes[offset++];
            if (count == 0) {
                return true;
            }

            if (offset + count > bytes.Length) {
                return false;
            }

            offset += count;
        }

        return false;
    }

    private static IEnumerable<int> EnumerateRows(int height, bool interlaced) {
        if (!interlaced) {
            for (int y = 0; y < height; y++) {
                yield return y;
            }

            yield break;
        }

        int[] starts = { 0, 4, 2, 1 };
        int[] steps = { 8, 8, 4, 2 };
        for (int pass = 0; pass < starts.Length; pass++) {
            for (int y = starts[pass]; y < height; y += steps[pass]) {
                yield return y;
            }
        }
    }

    private static int ReadUInt16LittleEndian(byte[] bytes, int offset) =>
        bytes[offset] | (bytes[offset + 1] << 8);

    private static string GetAscii(byte[] data, int offset, int count) =>
        System.Text.Encoding.ASCII.GetString(data, offset, count);

    private readonly struct FrameRectangle {
        internal FrameRectangle(int left, int top, int width, int height) {
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        internal int Left { get; }
        internal int Top { get; }
        internal int Width { get; }
        internal int Height { get; }
    }

    private sealed class LzwBitReader {
        private readonly byte[] _data;
        private int _bitOffset;

        internal LzwBitReader(byte[] data) {
            _data = data;
        }

        internal bool HasNoTrailingBytes => (_data.Length * 8) - _bitOffset < 8;

        internal int ReadBits(int count) {
            if (count <= 0 || count > 12 || _bitOffset + count > _data.Length * 8) {
                return -1;
            }

            int value = 0;
            for (int i = 0; i < count; i++) {
                int absolute = _bitOffset + i;
                int bit = (_data[absolute / 8] >> (absolute % 8)) & 1;
                value |= bit << i;
            }

            _bitOffset += count;
            return value;
        }
    }
}
