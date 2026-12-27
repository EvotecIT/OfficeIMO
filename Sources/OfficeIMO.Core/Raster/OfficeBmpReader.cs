namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-free BMP decoder for palette, 16-bit, 24-bit and 32-bit Windows bitmap images, run-length encoded ones included.
/// </summary>
internal static class OfficeBmpReader {
    private const int BitmapFileHeaderSize = 14;
    private const int BitmapInfoHeaderSize = 40;
    private const int BitmapCoreHeaderSize = 12;
    private const int BiRgbCompression = 0;
    private const int RunLength8 = 1;
    private const int RunLength4 = 2;

    /// <summary>
    /// Attempts to decode a BMP image into an RGBA raster buffer.
    /// </summary>
    public static bool TryDecode(byte[]? bytes, out OfficeRasterImage? image) =>
        TryDecode(bytes, CancellationToken.None, retainedManagedBytes: 0L, out image);

    internal static bool TryDecode(byte[]? bytes, CancellationToken cancellationToken, out OfficeRasterImage? image) {
        return TryDecode(bytes, cancellationToken, retainedManagedBytes: 0L, out image);
    }

    internal static bool TryDecode(
        byte[]? bytes,
        CancellationToken cancellationToken,
        long retainedManagedBytes,
        out OfficeRasterImage? image) {
        image = null;
        try {
            if (!TryReadLayout(bytes, cancellationToken, out BmpLayout layout)) return false;
            byte[] source = bytes!;
            if (!IsDecodeWorkingSetWithinLimit(
                    source.LongLength, layout.Width, layout.Height, retainedManagedBytes)) return false;

            OfficeRasterImage result = new OfficeRasterImage(layout.Width, layout.Height);
            if (layout.BitsPerPixel < 24 || layout.Masks != null) {
                bool read = layout.Compression is RunLength8 or RunLength4
                    ? TryDecodeRunLength(source, layout, result, cancellationToken)
                    : TryDecodePacked(source, layout, result, cancellationToken);
                if (read) image = result;
                return read;
            }

            int bytesPerPixel = layout.BitsPerPixel / 8;
            bool hasAlphaChannel = layout.ExplicitAlpha || layout.UseLegacyAlpha && layout.BitsPerPixel == 32 && HasNonZeroAlpha(
                source, layout.PixelOffset, layout.Width, layout.Height, layout.RowStride, cancellationToken);
            for (int y = 0; y < layout.Height; y++) {
                cancellationToken.ThrowIfCancellationRequested();
                int sourceY = layout.TopDown ? y : layout.Height - 1 - y;
                int rowOffset = layout.PixelOffset + (sourceY * layout.RowStride);
                for (int x = 0; x < layout.Width; x++) {
                    if ((x & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    int pixel = rowOffset + (x * bytesPerPixel);
                    byte blue = source[pixel];
                    byte green = source[pixel + 1];
                    byte red = source[pixel + 2];
                    byte alpha = hasAlphaChannel ? source[pixel + 3] : (byte)255;
                    result.SetPixel(x, y, OfficeColor.FromRgba(red, green, blue, alpha));
                }
            }

            image = result;
            return true;
        } catch (OperationCanceledException) {
            image = null;
            throw;
        } catch {
            image = null;
            return false;
        }
    }

    internal static bool TryValidatePayload(byte[]? bytes, CancellationToken cancellationToken) {
        try {
            return TryReadLayout(bytes, cancellationToken, out _);
        } catch (OperationCanceledException) {
            throw;
        } catch {
            return false;
        }
    }

    internal static bool IsDecodeWorkingSetWithinLimit(
        long encodedBytes,
        int width,
        int height,
        long retainedManagedBytes = 0L) {
        try {
            long rgbaBytes = checked((long)width * height * 4L);
            long peakBytes = checked(
                encodedBytes + 24L + rgbaBytes + 24L + retainedManagedBytes);
            return encodedBytes > 0L && width > 0 && height > 0 && retainedManagedBytes >= 0L &&
                   peakBytes <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    private static bool TryReadLayout(
        byte[]? bytes,
        CancellationToken cancellationToken,
        out BmpLayout layout) {
        layout = default;
        cancellationToken.ThrowIfCancellationRequested();
        if (bytes == null || bytes.Length < BitmapFileHeaderSize + BitmapCoreHeaderSize) return false;
        OfficeRasterGuards.EnsurePayloadWithinLimits(bytes.Length, "BMP payload exceeds size limits.");
        if (bytes[0] != (byte)'B' || bytes[1] != (byte)'M') return false;

        uint declaredFileSize = ReadUInt32LittleEndian(bytes, 2);
        if (declaredFileSize != bytes.Length ||
            ReadUInt16LittleEndian(bytes, 6) != 0 ||
            ReadUInt16LittleEndian(bytes, 8) != 0) return false;

        int pixelOffset = ReadInt32LittleEndian(bytes, 10);
        int dibHeaderSize = ReadInt32LittleEndian(bytes, 14);
        bool core = dibHeaderSize == BitmapCoreHeaderSize;
        if (!core && (bytes.Length < BitmapFileHeaderSize + BitmapInfoHeaderSize || !OfficeDibHeaderLayout.IsSupportedWindowsInfoHeaderSize(dibHeaderSize)) ||
            pixelOffset < BitmapFileHeaderSize + dibHeaderSize || pixelOffset >= bytes.Length) return false;

        int width = core ? ReadUInt16LittleEndian(bytes, 18) : ReadInt32LittleEndian(bytes, 18);
        int signedHeight = core ? ReadUInt16LittleEndian(bytes, 20) : ReadInt32LittleEndian(bytes, 22);
        int planes = ReadUInt16LittleEndian(bytes, core ? 22 : 26);
        int bitsPerPixel = ReadUInt16LittleEndian(bytes, core ? 24 : 28);
        int compression = core ? BiRgbCompression : ReadInt32LittleEndian(bytes, 30);
        bool bitfields = compression == 3 || compression == 6;
        bool explicitAlpha = false;
        uint[]? masks = null;
        if (bitfields) {
            int maskOffset = BitmapFileHeaderSize + 40;
            int requiredMasks = compression == 6 || dibHeaderSize >= 56 ? 16 : 12;
            // Visio leaves the masks out of the pixel offset it stores; the file length shows that the pixels follow them.
            if (dibHeaderSize == BitmapInfoHeaderSize && compression == 3 && bitsPerPixel == 32 && pixelOffset == maskOffset &&
                bytes.Length == maskOffset + requiredMasks + Math.Abs((long)width * signedHeight) * 4L) pixelOffset += requiredMasks;
            if (bitsPerPixel is not (16 or 32) || maskOffset > bytes.Length - requiredMasks || pixelOffset < maskOffset + requiredMasks) return false;
            masks = new uint[4];
            for (int index = 0; index < requiredMasks / 4; index++) masks[index] = ReadUInt32LittleEndian(bytes, maskOffset + index * 4);
            if ((masks[0] | masks[1] | masks[2]) == 0) return false;
            explicitAlpha = masks[3] != 0;
            // The usual byte order takes the shorter path of plain 32-bit pixels.
            if (bitsPerPixel == 32 && masks[0] == 0x00FF0000U && masks[1] == 0x0000FF00U && masks[2] == 0x000000FFU && masks[3] is 0U or 0xFF000000U) masks = null;
        } else if (bitsPerPixel == 16) {
            masks = new[] { 0x7C00U, 0x03E0U, 0x001FU, 0U };
        }
        bool runLength = compression == RunLength8 && bitsPerPixel == 8 || compression == RunLength4 && bitsPerPixel == 4;
        if (width <= 0 || signedHeight == 0 || signedHeight == int.MinValue || planes != 1 || compression != BiRgbCompression && !bitfields && !runLength ||
            runLength && signedHeight < 0 || bitsPerPixel is not (1 or 2 or 4 or 8 or 16 or 24 or 32)) return false;

        int paletteOffset = BitmapFileHeaderSize + dibHeaderSize, paletteEntrySize = core ? 3 : 4, paletteEntries = 0;
        if (bitsPerPixel <= 8) {
            uint used = core ? 0U : ReadUInt32LittleEndian(bytes, 46);
            paletteEntries = used == 0U || used > 1U << bitsPerPixel ? 1 << bitsPerPixel : (int)used;
            paletteEntries = Math.Min(paletteEntries, (pixelOffset - paletteOffset) / paletteEntrySize);
            if (paletteEntries <= 0) return false;
        }

        int height = Math.Abs(signedHeight);
        if (!OfficeRasterGuards.TryEnsurePixelCount(width, height, out _)) return false;
        int rowStride = checked(((width * bitsPerPixel) + 31) / 32 * 4);
        long pixelLength = (long)rowStride * height;
        if (runLength) {
            // The runs end where the colour profile of a version 5 header starts.
            pixelLength = bytes.Length - pixelOffset;
            if (dibHeaderSize == 124 && ReadUInt32LittleEndian(bytes, 70) is 0x4C494E4BU or 0x4D424544U) {
                long available = (long)BitmapFileHeaderSize + ReadUInt32LittleEndian(bytes, 126) - pixelOffset;
                if (available > 0 && available < pixelLength) pixelLength = available;
                if (ReadUInt32LittleEndian(bytes, 34) > pixelLength) return false;
            }
        }
        if (pixelOffset + pixelLength > bytes.Length ||
            !core && !OfficeBitmapV5ProfileValidator.TryValidate(
                bytes,
                BitmapFileHeaderSize,
                dibHeaderSize,
                pixelOffset,
                pixelLength,
                bytes.Length,
                out _,
                out _)) return false;

        layout = new BmpLayout(
            pixelOffset, width, height, rowStride, bitsPerPixel, signedHeight < 0, explicitAlpha, compression == BiRgbCompression,
            compression, masks, paletteOffset, paletteEntries, paletteEntrySize, (int)(pixelOffset + pixelLength));
        return true;
    }

    /// <summary>Reads palette pixels of up to eight bits and pixels whose channels are given by bit masks.</summary>
    private static bool TryDecodePacked(byte[] source, BmpLayout layout, OfficeRasterImage result, CancellationToken cancellationToken) {
        byte[] target = result.PixelBuffer;
        int bits = layout.BitsPerPixel, to = 0;
        for (int y = 0; y < layout.Height; y++) {
            int row = layout.PixelOffset + (layout.TopDown ? y : layout.Height - 1 - y) * layout.RowStride;
            for (int x = 0; x < layout.Width; x++, to += 4) {
                if ((x & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (layout.Masks is { } masks) {
                    uint pixel = bits == 16 ? (uint)ReadUInt16LittleEndian(source, row + x * 2) : ReadUInt32LittleEndian(source, row + x * 4);
                    target[to] = ReadChannel(pixel, masks[0]);
                    target[to + 1] = ReadChannel(pixel, masks[1]);
                    target[to + 2] = ReadChannel(pixel, masks[2]);
                    target[to + 3] = masks[3] == 0 ? (byte)255 : ReadChannel(pixel, masks[3]);
                } else {
                    long bit = (long)x * bits;
                    WritePaletteColor(source, layout, source[row + (int)(bit / 8)] >> 8 - bits - (int)(bit % 8) & (1 << bits) - 1, target, to);
                }
            }
        }
        return true;
    }

    private static byte ReadChannel(uint pixel, uint mask) {
        if (mask == 0) return 0;
        int shift = 0;
        while ((mask >> shift & 1) == 0) shift++;
        ulong value = (pixel & mask) >> shift, maximum = mask >> shift;
        return (byte)((value * 255UL + maximum / 2UL) / maximum);
    }

    private static void WritePaletteColor(byte[] source, BmpLayout layout, int index, byte[] target, int to) {
        // An index past the end of the palette is black.
        if (index < layout.PaletteEntries) {
            int entry = layout.PaletteOffset + index * layout.PaletteEntrySize;
            target[to] = source[entry + 2];
            target[to + 1] = source[entry + 1];
            target[to + 2] = source[entry];
        }
        target[to + 3] = 255;
    }

    /// <summary>Reads run-length encoded 4-bit and 8-bit pixels. Pixels the runs skip stay transparent.</summary>
    private static bool TryDecodeRunLength(byte[] source, BmpLayout layout, OfficeRasterImage result, CancellationToken cancellationToken) {
        byte[] target = result.PixelBuffer;
        bool nibbles = layout.Compression == RunLength4;
        int position = layout.PixelOffset, end = layout.PixelEnd, x = 0, y = 0;
        while (position <= end - 2) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = source[position], value = source[position + 1];
            position += 2;
            if (count > 0) {
                for (int index = 0; index < count && x < layout.Width; index++) Put(nibbles ? (index & 1) == 0 ? value >> 4 : value & 15 : value);
            } else if (value == 0) {
                x = 0;
                y++;
            } else if (value == 1) {
                return true;
            } else if (value == 2) {
                if (position > end - 2) return false;
                x += source[position];
                y += source[position + 1];
                position += 2;
            } else {
                int bytes = nibbles ? (value + 1) / 2 : value;
                if (position > end - bytes) return false;
                for (int index = 0; index < value; index++) {
                    int pixel = nibbles ? source[position + index / 2] >> ((index & 1) == 0 ? 4 : 0) & 15 : source[position + index];
                    Put(pixel);
                }
                position += bytes + (bytes & 1);
            }
            if (y >= layout.Height) return true;
        }
        // Writers leave out the end marker. Half a command is a cut-off file, unless it is only padding after the last pixel.
        return position >= end ? y > 0 || x > 0 : y == layout.Height - 1 && x >= layout.Width;

        void Put(int index) {
            if (x < layout.Width && y < layout.Height) WritePaletteColor(source, layout, index, target, ((layout.Height - 1 - y) * layout.Width + x) * 4);
            x++;
        }
    }

    private static int ReadInt32LittleEndian(byte[] bytes, int offset) =>
        bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24);

    private static int ReadUInt16LittleEndian(byte[] bytes, int offset) =>
        bytes[offset] | (bytes[offset + 1] << 8);

    private static uint ReadUInt32LittleEndian(byte[] bytes, int offset) =>
        (uint)(bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24));

    private static bool HasNonZeroAlpha(
        byte[] bytes,
        int pixelOffset,
        int width,
        int height,
        int rowStride,
        CancellationToken cancellationToken) {
        for (int y = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            int rowOffset = pixelOffset + (y * rowStride);
            for (int x = 0; x < width; x++) {
                if ((x & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (bytes[rowOffset + (x * 4) + 3] != 0) {
                    return true;
                }
            }
        }

        return false;
    }

    private readonly struct BmpLayout {
        internal BmpLayout(
            int pixelOffset,
            int width,
            int height,
            int rowStride,
            int bitsPerPixel,
            bool topDown,
            bool explicitAlpha = false,
            bool useLegacyAlpha = false,
            int compression = BiRgbCompression,
            uint[]? masks = null,
            int paletteOffset = 0,
            int paletteEntries = 0,
            int paletteEntrySize = 4,
            int pixelEnd = 0) {
            PixelOffset = pixelOffset;
            Width = width;
            Height = height;
            RowStride = rowStride;
            BitsPerPixel = bitsPerPixel;
            TopDown = topDown;
            ExplicitAlpha = explicitAlpha;
            UseLegacyAlpha = useLegacyAlpha;
            Compression = compression;
            Masks = masks;
            PaletteOffset = paletteOffset;
            PaletteEntries = paletteEntries;
            PaletteEntrySize = paletteEntrySize;
            PixelEnd = pixelEnd;
        }

        internal int Compression { get; }
        /// <summary>The red, green, blue and alpha bits of a 16-bit or unusual 32-bit pixel.</summary>
        internal uint[]? Masks { get; }
        internal int PaletteOffset { get; }
        internal int PaletteEntries { get; }
        internal int PaletteEntrySize { get; }

        internal int PixelOffset { get; }
        internal int PixelEnd { get; }
        internal int Width { get; }
        internal int Height { get; }
        internal int RowStride { get; }
        internal int BitsPerPixel { get; }
        internal bool TopDown { get; }
        internal bool ExplicitAlpha { get; }
        internal bool UseLegacyAlpha { get; }
    }
}
