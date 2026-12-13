namespace OfficeIMO.Drawing;

/// <summary>
/// Decodes Windows device-independent bitmap payloads that omit the BMP file header,
/// as commonly embedded in RTF <c>\dibitmap</c> pictures.
/// </summary>
internal static class OfficeDibReader {
    private const int BitmapFileHeaderSize = 14;
    private const int BitmapInfoHeaderSize = 40;

    /// <summary>Attempts to decode an uncompressed 24-bit or 32-bit DIB into an RGBA raster.</summary>
    public static bool TryDecode(byte[]? dibBytes, out OfficeRasterImage? image) =>
        TryDecode(dibBytes, new OfficeRasterDecodeOptions(), out image);

    internal static bool TryDecode(
        byte[]? dibBytes,
        OfficeRasterDecodeOptions options,
        out OfficeRasterImage? image) {
        image = null;
        try {
            ArgumentNullException.ThrowIfNull(options);
            options.Validate();
            options.CancellationToken.ThrowIfCancellationRequested();
            if (dibBytes == null || dibBytes.Length < BitmapInfoHeaderSize ||
                dibBytes.Length > options.MaximumEncodedBytes) return false;
            int dibHeaderSize = ReadInt32LittleEndian(dibBytes, 0);
            if (dibHeaderSize < BitmapInfoHeaderSize || dibHeaderSize > dibBytes.Length) return false;

            int width = ReadInt32LittleEndian(dibBytes, 4);
            int signedHeight = ReadInt32LittleEndian(dibBytes, 8);
            if (width <= 0 || signedHeight == 0 ||
                !OfficeRasterImageDecoder.IsWithinPixelLimit(
                    width, Math.Abs(signedHeight), options.MaximumDecodedPixels)) return false;

            int bitsPerPixel = ReadUInt16LittleEndian(dibBytes, 14);
            int compression = ReadInt32LittleEndian(dibBytes, 16);
            if ((bitsPerPixel != 24 && bitsPerPixel != 32) || compression != 0) return false;

            int pixelOffset = checked(BitmapFileHeaderSize + dibHeaderSize);
            int bmpLength = checked(BitmapFileHeaderSize + dibBytes.Length);
            long retainedManagedBytes = checked(
                options.RetainedManagedBytes + dibBytes.LongLength + 24L);
            if (bmpLength > OfficeRasterGuards.MaximumEncodedBytes ||
                !OfficeBmpReader.IsDecodeWorkingSetWithinLimit(
                    bmpLength, width, Math.Abs(signedHeight), retainedManagedBytes)) return false;
            byte[] bmpBytes = new byte[bmpLength];
            bmpBytes[0] = (byte)'B';
            bmpBytes[1] = (byte)'M';
            WriteInt32LittleEndian(bmpBytes, 2, bmpBytes.Length);
            WriteInt32LittleEndian(bmpBytes, 10, pixelOffset);
            CopyWithCancellation(
                dibBytes, bmpBytes, BitmapFileHeaderSize, options.CancellationToken);
            return OfficeBmpReader.TryDecode(
                bmpBytes, options.CancellationToken, retainedManagedBytes, out image);
        } catch (OperationCanceledException) {
            image = null;
            throw;
        } catch {
            image = null;
            return false;
        }
    }

    /// <summary>Reads uncompressed bottom-up 4-bit and 8-bit DIBs with a full RGBQUAD palette.</summary>
    internal static bool TryDecodeIndexed(byte[] bytes, OfficeRasterDecodeOptions options, out OfficeRasterImage? image) {
        image = null;
        options.Validate();
        var token = options.CancellationToken;
        token.ThrowIfCancellationRequested();
        if (bytes.Length < BitmapInfoHeaderSize || bytes.Length > options.MaximumEncodedBytes ||
            ReadInt32LittleEndian(bytes, 0) != BitmapInfoHeaderSize || ReadUInt16LittleEndian(bytes, 12) != 1 ||
            ReadInt32LittleEndian(bytes, 16) != 0) return false;

        int width = ReadInt32LittleEndian(bytes, 4), height = ReadInt32LittleEndian(bytes, 8);
        int depth = ReadUInt16LittleEndian(bytes, 14);
        if (depth is not (4 or 8) ||
            !OfficeRasterGuards.TryEnsurePixelCount(width, height, options.MaximumDecodedPixels, out _) ||
            !OfficeBmpReader.IsDecodeWorkingSetWithinLimit(bytes.Length, width, height, options.RetainedManagedBytes))
            return false;
        int paletteSize = 1 << depth;
        int used = ReadInt32LittleEndian(bytes, 32), important = ReadInt32LittleEndian(bytes, 36);
        if ((used != 0 && used != paletteSize) || important < 0 || important > paletteSize) return false;
        int start = BitmapInfoHeaderSize + paletteSize * 4;
        int stride = ((width * depth + 31) / 32) * 4;
        long size = (long)stride * height;
        if (ReadInt32LittleEndian(bytes, 20) != size || start + size > bytes.Length) return false;

        var result = new OfficeRasterImage(width, height);
        var rgba = result.PixelBuffer;
        int destination = 0;
        for (int y = height - 1; y >= 0; y--) {
            int row = start + y * stride;
            for (int x = 0; x < width; x++) {
                if ((destination & 0xffff) == 0) token.ThrowIfCancellationRequested();
                int index = depth == 8 ? bytes[row + x] :
                    (bytes[row + x / 2] >> ((x & 1) == 0 ? 4 : 0)) & 15;
                int color = BitmapInfoHeaderSize + 4 * index;
                rgba[destination++] = bytes[color + 2];
                rgba[destination++] = bytes[color + 1];
                rgba[destination++] = bytes[color];
                rgba[destination++] = 255; // RGBQUAD's fourth byte is reserved.
            }
        }
        image = result;
        return true;
    }

    private static int ReadInt32LittleEndian(byte[] bytes, int offset) =>
        bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24);

    private static int ReadUInt16LittleEndian(byte[] bytes, int offset) =>
        bytes[offset] | (bytes[offset + 1] << 8);

    private static void WriteInt32LittleEndian(byte[] bytes, int offset, int value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
        bytes[offset + 2] = (byte)(value >> 16);
        bytes[offset + 3] = (byte)(value >> 24);
    }

    private static void CopyWithCancellation(
        byte[] source,
        byte[] destination,
        int destinationOffset,
        CancellationToken cancellationToken) {
        const int chunkBytes = 64 * 1024;
        int sourceOffset = 0;
        while (sourceOffset < source.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(chunkBytes, source.Length - sourceOffset);
            Buffer.BlockCopy(source, sourceOffset, destination, destinationOffset + sourceOffset, count);
            sourceOffset += count;
        }
    }
}
