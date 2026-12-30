namespace OfficeIMO.Drawing;

/// <summary>
/// Managed WebP encoding and decoding for RGBA images.
/// </summary>
/// <remarks>
/// Lossless encoding deterministically chooses predictor, subtract-green and cross-color transforms, a cost-based
/// LZ77 parse, a color cache and clustered Huffman groups, and falls back to a literal VP8L stream when that is
/// smaller. Large images, or little working memory, are coded in bands of rows. Explicit lossy encoding uses VP8 YUV 4:2:0 and exact alpha.
/// Decoding supports bounded VP8 keyframes with optional raw or lossless-compressed alpha and lossless VP8L.
/// Animations are composed frame by frame and written as changed rectangles.
/// </remarks>
internal static partial class OfficeWebpCodec {
    private const int LiteralHeaderBitCount = 1239;

    /// <summary>Returns whether the payload is a RIFF WebP container.</summary>
    public static bool IsWebp(byte[]? encodedBytes) =>
        encodedBytes != null && encodedBytes.Length >= 12 &&
        HasAscii(encodedBytes, 0, "RIFF") && HasAscii(encodedBytes, 8, "WEBP");

    /// <summary>Encodes an RGBA image as a lossless VP8L WebP image.</summary>
    public static byte[] Encode(OfficeRasterImage image) {
        return EncodeCore(image, includeResolutionMetadata: false, 96D, 96D);
    }

    /// <summary>Encodes an RGBA image as a lossless VP8L WebP image with Exif resolution metadata.</summary>
    public static byte[] Encode(OfficeRasterImage image, double dpiX, double dpiY) {
        ValidateDpi(dpiX, nameof(dpiX));
        ValidateDpi(dpiY, nameof(dpiY));
        return EncodeCore(image, includeResolutionMetadata: true, dpiX, dpiY);
    }

    private static byte[] EncodeCore(
        OfficeRasterImage image,
        bool includeResolutionMetadata,
        double dpiX,
        double dpiY,
        CancellationToken cancellationToken = default,
        long additionalRetainedManagedBytes = 0L,
        OfficeImageEncodingEffort effort = OfficeImageEncodingEffort.Balanced) {
        ArgumentNullException.ThrowIfNull(image);
        cancellationToken.ThrowIfCancellationRequested();
        if (image.Width > OfficeRasterImageEncoder.WebpMaximumDimension) throw new ArgumentOutOfRangeException(nameof(image), "WebP width cannot exceed 16,384 pixels.");
        if (image.Height > OfficeRasterImageEncoder.WebpMaximumDimension) throw new ArgumentOutOfRangeException(nameof(image), "WebP height cannot exceed 16,384 pixels.");

        byte[] pixels = image.PixelBuffer;
        bool hasAlpha = HasTransparency(pixels, cancellationToken);
        int literalPayloadLength = checked(1 + (int)((LiteralHeaderBitCount + pixels.LongLength * 8L + 7L) / 8L));
        byte[]? exif = includeResolutionMetadata
            ? CreateResolutionExif(image.Width, image.Height, dpiX, dpiY)
            : null;
        int literalFileLength = GetFileLength(literalPayloadLength, exif?.Length ?? 0);
        EnsureEncodingWorkingSet(pixels.LongLength, literalFileLength, 0L, exif?.LongLength ?? 0L,
            additionalRetainedManagedBytes);
        byte[]? compressedPayload = TryEncodeCompressedVp8l(image.Width, image.Height, hasAlpha, pixels,
            literalFileLength, exif?.LongLength ?? 0L, additionalRetainedManagedBytes, cancellationToken, effort: effort);
        cancellationToken.ThrowIfCancellationRequested();
        int payloadLength = compressedPayload != null && compressedPayload.Length < literalPayloadLength
            ? compressedPayload.Length
            : literalPayloadLength;
        int paddedPayloadLength = checked(payloadLength + (payloadLength & 1));
        int fileLength = GetFileLength(payloadLength, exif?.Length ?? 0);
        EnsureEncodingWorkingSet(
            pixels.LongLength,
            fileLength,
            compressedPayload?.LongLength ?? 0L,
            exif?.LongLength ?? 0L,
            additionalRetainedManagedBytes);
        int payloadOffset;
        byte[] output;
        if (exif == null) {
            output = new byte[fileLength];
            WriteAscii(output, 0, "RIFF");
            WriteUInt32(output, 4, fileLength - 8);
            WriteAscii(output, 8, "WEBP");
            WriteAscii(output, 12, "VP8L");
            WriteUInt32(output, 16, payloadLength);
            payloadOffset = 20;
        } else {
            int paddedExifLength = checked(exif.Length + (exif.Length & 1));
            output = new byte[fileLength];
            WriteAscii(output, 0, "RIFF");
            WriteUInt32(output, 4, fileLength - 8);
            WriteAscii(output, 8, "WEBP");
            WriteAscii(output, 12, "VP8X");
            WriteUInt32(output, 16, 10);
            output[20] = (byte)(0x08 | (hasAlpha ? 0x10 : 0x00));
            WriteUInt24(output, 24, image.Width - 1);
            WriteUInt24(output, 27, image.Height - 1);

            const int vp8lChunkOffset = 30;
            WriteAscii(output, vp8lChunkOffset, "VP8L");
            WriteUInt32(output, vp8lChunkOffset + 4, payloadLength);
            payloadOffset = vp8lChunkOffset + 8;

            int exifChunkOffset = payloadOffset + paddedPayloadLength;
            WriteAscii(output, exifChunkOffset, "EXIF");
            WriteUInt32(output, exifChunkOffset + 4, exif.Length);
            Buffer.BlockCopy(exif, 0, output, exifChunkOffset + 8, exif.Length);
        }

        if (compressedPayload != null && compressedPayload.Length == payloadLength) {
            for (int offset = 0; offset < payloadLength;) {
                cancellationToken.ThrowIfCancellationRequested();
                int count = Math.Min(16384, payloadLength - offset);
                Buffer.BlockCopy(compressedPayload, offset, output, payloadOffset + offset, count);
                offset += count;
            }
        } else {
            WriteLiteralPayload(output, payloadOffset, payloadLength, image.Width, image.Height, hasAlpha, pixels,
                cancellationToken);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return output;
    }

    private static void WriteLiteralPayload(
        byte[] output,
        int payloadOffset,
        int payloadLength,
        int width,
        int height,
        bool hasAlpha,
        byte[] pixels,
        CancellationToken cancellationToken) {
        output[payloadOffset] = 0x2F;
        var writer = new LsbBitWriter(output, payloadOffset + 1);
        writer.WriteBits((uint)(width - 1), 14);
        writer.WriteBits((uint)(height - 1), 14);
        writer.WriteBits(hasAlpha ? 1U : 0U, 1);
        writer.WriteBits(0, 3);

        writer.WriteBits(0, 1); // no transforms
        writer.WriteBits(0, 1); // no color cache
        writer.WriteBits(0, 1); // one Huffman code group for the whole image

        WriteLiteralTree(writer, 280);
        WriteLiteralTree(writer, 256);
        WriteLiteralTree(writer, 256);
        WriteLiteralTree(writer, 256);
        WriteSingleSymbolTree(writer);

        for (int offset = 0; offset < pixels.Length; offset += 4) {
            if ((offset & 0x3FFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            writer.WriteBits(ReverseByte(pixels[offset + 1]), 8); // green
            writer.WriteBits(ReverseByte(pixels[offset]), 8);     // red
            writer.WriteBits(ReverseByte(pixels[offset + 2]), 8); // blue
            writer.WriteBits(ReverseByte(pixels[offset + 3]), 8); // alpha
        }
        writer.Flush();
        if (writer.BytesWritten != payloadOffset + payloadLength) {
            throw new InvalidOperationException("The literal WebP payload length calculation is inconsistent.");
        }
    }

    private static byte[] CreateResolutionExif(int width, int height, double dpiX, double dpiY) {
        const int entryCount = 5;
        const int ifdOffset = 8;
        const int xResolutionOffset = ifdOffset + 2 + entryCount * 12 + 4;
        const int yResolutionOffset = xResolutionOffset + 8;
        byte[] output = new byte[yResolutionOffset + 8];

        output[0] = (byte)'I';
        output[1] = (byte)'I';
        WriteUInt16(output, 2, 42);
        WriteUInt32(output, 4, ifdOffset);
        WriteUInt16(output, ifdOffset, entryCount);
        WriteExifEntry(output, ifdOffset + 2, 256, 4, 1, width);
        WriteExifEntry(output, ifdOffset + 14, 257, 4, 1, height);
        WriteExifEntry(output, ifdOffset + 26, 282, 5, 1, xResolutionOffset);
        WriteExifEntry(output, ifdOffset + 38, 283, 5, 1, yResolutionOffset);
        WriteExifEntry(output, ifdOffset + 50, 296, 3, 1, 2);
        WriteRational(output, xResolutionOffset, dpiX);
        WriteRational(output, yResolutionOffset, dpiY);
        return output;
    }

    private static void WriteExifEntry(
        byte[] output,
        int offset,
        int tag,
        int type,
        int count,
        int valueOrOffset) {
        WriteUInt16(output, offset, tag);
        WriteUInt16(output, offset + 2, type);
        WriteUInt32(output, offset + 4, count);
        WriteUInt32(output, offset + 8, valueOrOffset);
    }

    private static void WriteRational(byte[] output, int offset, double value) {
        OfficeRational rational = OfficeUnsignedRational.FromPositiveDouble(value);
        WriteUInt32(output, offset, rational.Numerator);
        WriteUInt32(output, offset + 4, rational.Denominator);
    }

    /// <summary>
    /// Attempts to decode bounded ordinary lossless VP8L, including prediction, color,
    /// subtract-green, palette, LZ77, color-cache, and Huffman features.
    /// VP8 keyframes with raw or lossless-compressed alpha are also decoded; animations have their own entry point.
    /// </summary>
    public static bool TryDecode(byte[]? encodedBytes, out OfficeRasterImage? image) =>
        TryDecode(encodedBytes, CancellationToken.None, out image);

    internal static bool TryDecode(
        byte[]? encodedBytes,
        CancellationToken cancellationToken,
        out OfficeRasterImage? image) =>
        TryDecode(encodedBytes, cancellationToken, retainedManagedBytes: 0L, out image);

    internal static bool TryDecode(
        byte[]? encodedBytes,
        CancellationToken cancellationToken,
        long retainedManagedBytes,
        out OfficeRasterImage? image) {
        try {
            if (TryDecodeVp8(encodedBytes, cancellationToken, retainedManagedBytes, out image)) return true;
        } catch (Exception exception) when (
            exception is ArgumentException || exception is FormatException || exception is OverflowException ||
            exception is OutOfMemoryException) {
            image = null;
            return false;
        }
        if (TryDecodeLiteralSubset(
                encodedBytes, cancellationToken, retainedManagedBytes,
                out long failedLiteralAllocationBytes, out image)) return true;
        try {
            return TryDecodeVp8l(
                encodedBytes,
                cancellationToken,
                checked(retainedManagedBytes + failedLiteralAllocationBytes),
                out image);
        } catch (OverflowException) {
            image = null;
            return false;
        }
    }

    private static bool TryDecodeLiteralSubset(
        byte[]? encodedBytes,
        CancellationToken cancellationToken,
        long retainedManagedBytes,
        out long failedAllocationBytes,
        out OfficeRasterImage? image) {
        failedAllocationBytes = 0L;
        image = null;
        cancellationToken.ThrowIfCancellationRequested();
        if (!IsWebp(encodedBytes) || encodedBytes == null ||
            encodedBytes.Length < 22 ||
            encodedBytes.Length > OfficeRasterGuards.MaxEncodedBytes) {
            return false;
        }

        try {
            int riffLength = ReadUInt32(encodedBytes, 4);
            if (riffLength != encodedBytes.Length - 8 ||
                !TryFindChunk(encodedBytes, "VP8L", cancellationToken, out int payloadOffset, out int payloadLength) ||
                payloadLength < 5 ||
                encodedBytes[payloadOffset] != 0x2F) {
                return false;
            }

            var reader = new LsbBitReader(encodedBytes, payloadOffset + 1, payloadLength - 1);
            int width = checked((int)reader.ReadBits(14) + 1);
            int height = checked((int)reader.ReadBits(14) + 1);
            reader.ReadBits(1); // alpha hint
            if (reader.ReadBits(3) != 0 ||
                reader.ReadBits(1) != 0 || // no transforms
                reader.ReadBits(1) != 0 || // no color cache
                reader.ReadBits(1) != 0) { // one Huffman group
                return false;
            }
            if (!OfficeRasterGuards.TryEnsurePixelCount(width, height, out int pixels) ||
                !TryReadLiteralTree(reader, 280) ||
                !TryReadLiteralTree(reader, 256) ||
                !TryReadLiteralTree(reader, 256) ||
                !TryReadLiteralTree(reader, 256) ||
                !TryReadSingleSymbolTree(reader)) {
                return false;
            }

            if (!reader.HasBits((long)pixels * 32L)) {
                return false;
            }

            if (!IsLiteralDecodeWorkingSetWithinLimit(
                    encodedBytes.LongLength, pixels, retainedManagedBytes)) {
                return false;
            }

            failedAllocationBytes = checked(pixels * 4L + 24L);
            byte[] rgba = OfficeRasterGuards.AllocateRgba32(width, height, "WebP decoded pixels exceed the managed limit.");
            for (int pixel = 0; pixel < pixels; pixel++) {
                if ((pixel & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                int offset = pixel * 4;
                rgba[offset + 1] = (byte)ReverseByte((byte)reader.ReadBits(8));
                rgba[offset] = (byte)ReverseByte((byte)reader.ReadBits(8));
                rgba[offset + 2] = (byte)ReverseByte((byte)reader.ReadBits(8));
                rgba[offset + 3] = (byte)ReverseByte((byte)reader.ReadBits(8));
            }
            if (!reader.HasOnlyZeroPadding(cancellationToken)) {
                return false;
            }
            image = OfficeRasterImage.FromOwnedRgba32(width, height, rgba);
            failedAllocationBytes = 0L;
            return true;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        } catch (OutOfMemoryException) {
            return false;
        }
    }

    internal static bool IsLiteralDecodeWorkingSetWithinLimit(long encodedBytes, long pixels) {
        return IsLiteralDecodeWorkingSetWithinLimit(encodedBytes, pixels, retainedManagedBytes: 0L);
    }

    internal static bool IsLiteralDecodeWorkingSetWithinLimit(
        long encodedBytes,
        long pixels,
        long retainedManagedBytes) {
        try {
            long peakBytes = checked(
                encodedBytes + 24L + pixels * 4L + 24L + retainedManagedBytes);
            return encodedBytes > 0L && pixels > 0L && retainedManagedBytes >= 0L &&
                   peakBytes <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    internal static bool IsEncodingWorkingSetWithinLimit(
        long rgbaBytes,
        long outputBytes,
        long compressedCandidateBytes,
        long metadataBytes,
        long additionalRetainedManagedBytes = 0L) {
        try {
            if (rgbaBytes < 1L || outputBytes < 1L || compressedCandidateBytes < 0L || metadataBytes < 0L ||
                additionalRetainedManagedBytes < 0L || outputBytes > OfficeRasterGuards.MaxEncodedBytes) return false;
            long peakBytes = checked(
                additionalRetainedManagedBytes + rgbaBytes + 24L + outputBytes + 24L +
                (compressedCandidateBytes == 0L ? 0L : compressedCandidateBytes + 24L) +
                (metadataBytes == 0L ? 0L : metadataBytes + 24L));
            return peakBytes <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    private static void EnsureEncodingWorkingSet(
        long rgbaBytes,
        long outputBytes,
        long compressedCandidateBytes,
        long metadataBytes,
        long additionalRetainedManagedBytes = 0L) {
        if (!IsEncodingWorkingSetWithinLimit(
                rgbaBytes, outputBytes, compressedCandidateBytes, metadataBytes, additionalRetainedManagedBytes)) {
            throw new ArgumentException("WebP output exceeds encoded-size or managed working-set limits.");
        }
    }

    private static int GetFileLength(int payloadLength, int exifLength) {
        int paddedPayloadLength = checked(payloadLength + (payloadLength & 1));
        if (exifLength == 0) return checked(20 + paddedPayloadLength);
        int paddedExifLength = checked(exifLength + (exifLength & 1));
        return checked(12 + 18 + 8 + paddedPayloadLength + 8 + paddedExifLength);
    }

    private static bool TryFindChunk(
        byte[] input,
        string chunkType,
        CancellationToken cancellationToken,
        out int payloadOffset,
        out int payloadLength) {
        payloadOffset = 0;
        payloadLength = 0;
        int offset = 12;
        int chunkCount = 0;
        while (offset < input.Length) {
            if ((chunkCount++ & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (offset > input.Length - 8) return false;
            int chunkLength = ReadUInt32(input, offset + 4);
            int chunkPayloadOffset = checked(offset + 8);
            int chunkEnd = checked(chunkPayloadOffset + chunkLength);
            int paddedChunkEnd = checked(chunkEnd + (chunkLength & 1));
            if (chunkEnd > input.Length ||
                paddedChunkEnd > input.Length ||
                (chunkLength & 1) != 0 && input[chunkEnd] != 0) {
                return false;
            }

            if (HasAscii(input, offset, chunkType)) {
                if (payloadOffset != 0) return false;
                payloadOffset = chunkPayloadOffset;
                payloadLength = chunkLength;
            }

            offset = paddedChunkEnd;
        }

        return offset == input.Length && payloadOffset != 0;
    }

    private static void WriteLiteralTree(ILsbBitWriter writer, int alphabetSize) {
        writer.WriteBits(0, 1); // normal Huffman tree
        writer.WriteBits(8, 4); // store 12 code-length-code entries

        int[] codeLengthDepths = { 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1 };
        for (int i = 0; i < codeLengthDepths.Length; i++) {
            writer.WriteBits((uint)codeLengthDepths[i], 3);
        }

        writer.WriteBits(0, 1); // use the full alphabet length
        for (int i = 0; i < 256; i++) {
            writer.WriteBits(0, 1); // code-length symbol 8
        }

        if (alphabetSize == 280) {
            writer.WriteBits(1, 1);  // code-length symbol 18
            writer.WriteBits(13, 7); // 24 zero lengths (11 + 13)
        }
    }

    private static void WriteSingleSymbolTree(ILsbBitWriter writer) {
        writer.WriteBits(1, 1); // small tree
        writer.WriteBits(0, 1); // one symbol
        writer.WriteBits(0, 1); // symbol uses one bit
        writer.WriteBits(0, 1); // symbol zero
    }

    private static bool TryReadLiteralTree(LsbBitReader reader, int alphabetSize) {
        if (reader.ReadBits(1) != 0 || reader.ReadBits(4) != 8) return false;
        int[] codeLengthDepths = { 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1 };
        for (int index = 0; index < codeLengthDepths.Length; index++) {
            if (reader.ReadBits(3) != (uint)codeLengthDepths[index]) return false;
        }
        if (reader.ReadBits(1) != 0) return false;
        for (int index = 0; index < 256; index++) {
            if (reader.ReadBits(1) != 0) return false;
        }
        return alphabetSize != 280 ||
               reader.ReadBits(1) == 1 && reader.ReadBits(7) == 13;
    }

    private static bool TryReadSingleSymbolTree(LsbBitReader reader) =>
        reader.ReadBits(1) == 1 &&
        reader.ReadBits(1) == 0 &&
        reader.ReadBits(1) == 0 &&
        reader.ReadBits(1) == 0;

    private static uint ReverseByte(byte value) {
        uint reversed = value;
        reversed = ((reversed & 0x55U) << 1) | ((reversed >> 1) & 0x55U);
        reversed = ((reversed & 0x33U) << 2) | ((reversed >> 2) & 0x33U);
        return ((reversed & 0x0FU) << 4) | ((reversed >> 4) & 0x0FU);
    }

    private static bool HasTransparency(byte[] pixels, CancellationToken cancellationToken = default) {
        for (int i = 3; i < pixels.Length; i += 4) {
            if ((i & 0x3FFF) == 3) cancellationToken.ThrowIfCancellationRequested();
            if (pixels[i] != 255) return true;
        }

        return false;
    }

    private static bool HasAscii(byte[] data, int offset, string value) {
        if (offset < 0 || offset + value.Length > data.Length) return false;
        for (int i = 0; i < value.Length; i++) {
            if (data[offset + i] != (byte)value[i]) return false;
        }

        return true;
    }

    private static void WriteAscii(byte[] output, int offset, string value) {
        for (int i = 0; i < value.Length; i++) output[offset + i] = (byte)value[i];
    }

    private static void WriteUInt32(byte[] output, int offset, int value) {
        output[offset] = (byte)value;
        output[offset + 1] = (byte)(value >> 8);
        output[offset + 2] = (byte)(value >> 16);
        output[offset + 3] = (byte)(value >> 24);
    }

    private static void WriteUInt32(byte[] output, int offset, uint value) {
        output[offset] = (byte)value;
        output[offset + 1] = (byte)(value >> 8);
        output[offset + 2] = (byte)(value >> 16);
        output[offset + 3] = (byte)(value >> 24);
    }

    private static void WriteUInt16(byte[] output, int offset, int value) {
        output[offset] = (byte)value;
        output[offset + 1] = (byte)(value >> 8);
    }

    private static void WriteUInt24(byte[] output, int offset, int value) {
        output[offset] = (byte)value;
        output[offset + 1] = (byte)(value >> 8);
        output[offset + 2] = (byte)(value >> 16);
    }

    private static void ValidateDpi(double dpi, string name) {
        if (dpi < OfficeRasterImageEncoder.WebpMinimumDpi ||
            double.IsNaN(dpi) ||
            double.IsInfinity(dpi) ||
            dpi > OfficeRasterImageEncoder.WebpMaximumDpi) {
            throw new ArgumentOutOfRangeException(name, "WebP DPI must be finite and between 0.0001 and 1,000,000.");
        }
        OfficeUnsignedRational.FromPositiveDouble(dpi, name);
    }

    private static int ReadUInt32(byte[] input, int offset) {
        if (offset < 0 || offset > input.Length - 4) throw new FormatException("WebP integer field is truncated.");
        uint value = (uint)(input[offset] |
                            input[offset + 1] << 8 |
                            input[offset + 2] << 16 |
                            input[offset + 3] << 24);
        if (value > int.MaxValue) throw new FormatException("WebP length exceeds supported integer bounds.");
        return (int)value;
    }

    private sealed class LsbBitWriter : ILsbBitWriter {
        private readonly byte[] _output;
        private int _offset;
        private ulong _buffer;
        private int _bitCount;

        public LsbBitWriter(byte[] output, int offset) {
            _output = output;
            _offset = offset;
        }

        public int BytesWritten => _offset;

        public void WriteBits(uint value, int count) {
            ArgumentOutOfRangeException.ThrowIfNegative(count);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(count, 32);
            ulong mask = count == 32 ? uint.MaxValue : ((1UL << count) - 1UL);
            _buffer |= ((ulong)value & mask) << _bitCount;
            _bitCount += count;
            while (_bitCount >= 8) {
                WriteByte((byte)_buffer);
                _buffer >>= 8;
                _bitCount -= 8;
            }
        }

        public void Flush() {
            if (_bitCount > 0) {
                WriteByte((byte)_buffer);
                _buffer = 0;
                _bitCount = 0;
            }
        }

        private void WriteByte(byte value) {
            if (_offset >= _output.Length) {
                throw new InvalidOperationException("The literal WebP payload exceeded its computed length.");
            }
            _output[_offset++] = value;
        }
    }

    private sealed class LsbBitReader {
        private readonly byte[] _input;
        private readonly int _end;
        private int _offset;
        private ulong _buffer;
        private int _bitCount;

        internal LsbBitReader(byte[] input, int offset, int count) {
            _input = input;
            _offset = offset;
            _end = checked(offset + count);
            if (offset < 0 || count < 0 || _end > input.Length) {
                throw new FormatException("WebP bitstream is truncated.");
            }
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        internal uint ReadBits(int count) {
            uint value = PeekBits(count);
            _buffer >>= count;
            _bitCount -= count;
            return value;
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        internal uint PeekBits(int count) {
            if (count < 0 || count > 32) throw new FormatException("WebP bit count is invalid.");
            if (_bitCount < count) Refill(count);
            ulong mask = count == 32 ? uint.MaxValue : (1UL << count) - 1UL;
            return (uint)(_buffer & mask);
        }

        // Buffers whole bytes up to 64 bits; only a read that needs missing bits fails.
        private void Refill(int count) {
            Fill();
            if (_bitCount < count) throw new FormatException("WebP bitstream is truncated.");
        }

        // Tops the buffer up to at least 56 bits while input remains. The wide load also places
        // later bytes above the counted bits; they are the same bytes a later fill adds again,
        // so OR-ing them in twice leaves the buffer unchanged.
        private void Fill() {
            if (_bitCount < 0 || _offset >= _end) return;
            _buffer |= LoadWord(_input, _offset, _end) << _bitCount;
            int bytes = Math.Min((63 - _bitCount) >> 3, _end - _offset);
            _offset += bytes;
            _bitCount += bytes << 3;
        }

        /// <summary>Tops up bit state held in locals to at least 45 bits; the caller ensures eight more bytes of input.</summary>
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        internal static void RefillWord(byte[] input, ref int offset, ref ulong buffer, ref int count) {
#if NET8_0_OR_GREATER
            buffer |= System.Buffers.Binary.BinaryPrimitives.ReadUInt64LittleEndian(input.AsSpan(offset)) << count;
#else
            // The framework load costs more than guessing when it is due; 45 bits cover three prefix codes.
            if (count >= 45) return;
            buffer |= LoadWord(input, offset, input.Length) << count;
#endif
            offset += (63 - count) >> 3;
            count |= 56;
        }

        /// <summary>Loads up to eight bytes from <paramref name="offset"/>; bytes past the end read as zero.</summary>
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        internal static ulong LoadWord(byte[] input, int offset, int end) {
            int available = end - offset;
            if (available >= 8 && BitConverter.IsLittleEndian) {
#if NET8_0_OR_GREATER
                return System.Runtime.CompilerServices.Unsafe.ReadUnaligned<ulong>(ref input[offset]);
#else
                return BitConverter.ToUInt64(input, offset);
#endif
            }
            return LoadTail(input, offset, available);
        }

        private static ulong LoadTail(byte[] input, int offset, int available) {
            ulong value = 0;
            int count = Math.Min(8, available);
            for (int index = 0; index < count; index++) value |= (ulong)input[offset + index] << (index * 8);
            return value;
        }

        /// <summary>
        /// Returns the buffered bits with at least 32 valid bits while input remains. Bits beyond the
        /// payload read as zero; consuming them is recorded by <see cref="IsOverrun"/>.
        /// </summary>
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        internal ulong PrefetchBits() {
            if (_bitCount < 32) Fill();
            return _buffer;
        }

        /// <summary>Consumes bits returned by <see cref="PrefetchBits"/>.</summary>
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        internal void SkipBits(int count) {
            _buffer >>= count;
            _bitCount -= count;
        }

        // The pixel loop keeps this state in locals and hands it back for less frequent reads.
        internal byte[] Input => _input;
        internal int End => _end;
        internal int Offset => _offset;
        internal ulong Buffer => _buffer;
        internal int BitCount => _bitCount;

        internal void Resume(int offset, ulong buffer, int bitCount) {
            _offset = offset;
            _buffer = buffer;
            _bitCount = bitCount;
        }

        /// <summary>Gets whether a prefix-code read consumed bits past the end of the payload.</summary>
        internal bool IsOverrun => _bitCount < 0;

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        internal bool HasBits(long count) =>
            count >= 0L &&
            count <= _bitCount + ((long)_end - _offset) * 8L;

        internal bool HasOnlyZeroPadding(CancellationToken cancellationToken) {
            if (_bitCount < 0) return false;
            if (_bitCount > 0) {
                ulong mask = (1UL << _bitCount) - 1UL;
                if ((_buffer & mask) != 0UL) return false;
            }
            int checkedBytes = 0;
            while (_offset < _end) {
                if ((checkedBytes++ & 65535) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (_input[_offset++] != 0) return false;
            }
            return true;
        }
    }
}
