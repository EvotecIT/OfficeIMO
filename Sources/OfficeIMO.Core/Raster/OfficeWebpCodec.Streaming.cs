#if NET8_0_OR_GREATER
using System.Buffers;
#endif

namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    private const int LiteralStreamBufferSize = 16 * 1024;
    /// <summary>Encodes an RGBA image directly to a caller-owned writable stream.</summary>
    /// <remarks>The destination remains open. Uses bounded VP8L compression, in bands of rows for large images, with literal fallback when memory does not suffice.</remarks>
    public static void EncodeTo(OfficeRasterImage image, Stream destination) {
        EncodeStreaming(image, destination, includeResolutionMetadata: false, 96D, 96D, CancellationToken.None);
    }

    /// <summary>Encodes an RGBA image with Exif resolution metadata directly to a writable stream.</summary>
    /// <remarks>The destination remains open. Uses bounded VP8L compression, in bands of rows for large images, with literal fallback when memory does not suffice.</remarks>
    public static void EncodeTo(
        OfficeRasterImage image,
        Stream destination,
        double dpiX,
        double dpiY) {
        ValidateDpi(dpiX, nameof(dpiX));
        ValidateDpi(dpiY, nameof(dpiY));
        EncodeStreaming(image, destination, includeResolutionMetadata: true, dpiX, dpiY, CancellationToken.None);
    }

    internal static void EncodeTo(
        OfficeRasterImage image,
        Stream destination,
        double? dpiX,
        double? dpiY,
        CancellationToken cancellationToken,
        Action<OfficeRasterEncodingCheckpoint>? checkpointObserver = null) {
        bool writeResolution = dpiX.HasValue && dpiY.HasValue;
        if (writeResolution) {
            ValidateDpi(dpiX!.Value, nameof(dpiX));
            ValidateDpi(dpiY!.Value, nameof(dpiY));
        }
        EncodeStreaming(image, destination, writeResolution, dpiX ?? 96D, dpiY ?? 96D, cancellationToken, checkpointObserver);
    }

#if NET8_0_OR_GREATER
    /// <summary>Encodes an RGBA image directly to a caller-owned buffer writer.</summary>
    public static void EncodeTo(OfficeRasterImage image, IBufferWriter<byte> destination) {
        ArgumentNullException.ThrowIfNull(destination);
        using var stream = new OfficeBufferWriterStream(destination);
        EncodeTo(image, stream);
    }

    /// <summary>Encodes an RGBA image with Exif resolution metadata directly to a buffer writer.</summary>
    public static void EncodeTo(
        OfficeRasterImage image,
        IBufferWriter<byte> destination,
        double dpiX,
        double dpiY) {
        ArgumentNullException.ThrowIfNull(destination);
        using var stream = new OfficeBufferWriterStream(destination);
        EncodeTo(image, stream, dpiX, dpiY);
    }
#endif

    private static void EncodeStreaming(
        OfficeRasterImage image,
        Stream destination,
        bool includeResolutionMetadata,
        double dpiX,
        double dpiY,
        CancellationToken cancellationToken,
        Action<OfficeRasterEncodingCheckpoint>? checkpointObserver = null,
        long additionalRetainedManagedBytes = 0L,
        bool materializeOutput = false,
        OfficeImageEncodingEffort effort = OfficeImageEncodingEffort.Balanced,
        byte[]? colorProfile = null) {
        ArgumentNullException.ThrowIfNull(image);
        ArgumentOutOfRangeException.ThrowIfLessThan(additionalRetainedManagedBytes, 0L);
        OfficeRasterOutput.EnsureWritable(destination);
        cancellationToken.ThrowIfCancellationRequested();
        if (image.Width > OfficeRasterImageEncoder.WebpMaximumDimension) throw new ArgumentOutOfRangeException(nameof(image), "WebP width cannot exceed 16,384 pixels.");
        if (image.Height > OfficeRasterImageEncoder.WebpMaximumDimension) throw new ArgumentOutOfRangeException(nameof(image), "WebP height cannot exceed 16,384 pixels.");

        byte[] pixels = image.PixelBuffer;
        bool hasAlpha = HasTransparency(pixels, cancellationToken);
        int literalPayloadLength = checked(1 + (int)((LiteralHeaderBitCount + pixels.LongLength * 8L + 7L) / 8L));
        byte[]? exif = includeResolutionMetadata
            ? CreateResolutionExif(image.Width, image.Height, dpiX, dpiY)
            : null;
        // The profile chunk, and the extended header when nothing else needs it.
        int profileBytes = colorProfile == null ? 0 : checked(8 + colorProfile.Length + (colorProfile.Length & 1) + (exif == null ? 18 : 0));
        additionalRetainedManagedBytes = checked(additionalRetainedManagedBytes + 4L * profileBytes);
        byte[]? compressedPayload;
        try {
            // The candidate builder already reserves the source, pixel workspace,
            // match chains, payload-growth peak, metadata and a materialized output.
            // Include the caller's existing backing storage and stream headers as well.
            long retainedOutput = OfficeRasterOutput.TryGetMemoryStream(destination, out MemoryStream? memory)
                ? checked(OfficeRasterOutput.GetMemoryStreamBackingBytes(memory!) + 24L) : 0L;
            compressedPayload = TryEncodeCompressedVp8l(image.Width, image.Height, hasAlpha, pixels,
                GetFileLength(literalPayloadLength, exif?.Length ?? 0), exif?.LongLength ?? 0L,
                checked(additionalRetainedManagedBytes + retainedOutput + 128L), cancellationToken, checkpointObserver, effort);
        } catch (OverflowException) {
            throw new ArgumentException("WebP encoding exceeds the managed working-set limit.", nameof(image));
        }
        // Streaming uses compressed VP8L whenever its bounded workspace is available,
        // including high-entropy images. It never allocates a whole RIFF output buffer.
        // An actual destination-growth peak can still require the literal fallback.
        if (compressedPayload != null && !IsVp8lStreamWorkingSetWithinLimit(image, destination,
                compressedPayload.Length, compressedPayload.LongLength + 24L, exif, profileBytes, materializeOutput,
                additionalRetainedManagedBytes, compressed: true)) compressedPayload = null;
        int payloadLength = compressedPayload?.Length ?? literalPayloadLength;
        int fileLength = checked(GetFileLength(payloadLength, exif?.Length ?? 0) + profileBytes);
        if (fileLength > OfficeRasterGuards.MaxEncodedBytes) {
            throw new ArgumentException("WebP output exceeds encoded-size limits.", nameof(image));
        }
        if (!IsVp8lStreamWorkingSetWithinLimit(image, destination, payloadLength,
                compressedPayload == null ? 0L : compressedPayload.LongLength + 24L,
                exif, profileBytes, materializeOutput, additionalRetainedManagedBytes, compressedPayload != null)) {
            throw new ArgumentException("WebP encoding exceeds the managed working-set limit.", nameof(image));
        }
        cancellationToken.ThrowIfCancellationRequested();

        byte[] header;
        if (exif == null && colorProfile == null) {
            header = new byte[20];
            WriteAscii(header, 0, "RIFF");
            WriteUInt32(header, 4, fileLength - 8);
            WriteAscii(header, 8, "WEBP");
            WriteAscii(header, 12, "VP8L");
            WriteUInt32(header, 16, payloadLength);
        } else {
            header = new byte[colorProfile == null ? 38 : 30];
            WriteAscii(header, 0, "RIFF");
            WriteUInt32(header, 4, fileLength - 8);
            WriteAscii(header, 8, "WEBP");
            WriteAscii(header, 12, "VP8X");
            WriteUInt32(header, 16, 10);
            header[20] = (byte)((exif != null ? 0x08 : 0x00) | (hasAlpha ? 0x10 : 0x00) | (colorProfile != null ? 0x20 : 0x00));
            WriteUInt24(header, 24, image.Width - 1);
            WriteUInt24(header, 27, image.Height - 1);
            if (colorProfile != null) {
                destination.Write(header, 0, header.Length);
                WriteLossyWebpChunk(destination, "ICCP", colorProfile, cancellationToken);
                header = new byte[8];
            }
            WriteAscii(header, header.Length - 8, "VP8L");
            WriteUInt32(header, header.Length - 4, payloadLength);
        }
        destination.Write(header, 0, header.Length);
        cancellationToken.ThrowIfCancellationRequested();
        if (compressedPayload != null) {
            for (int offset = 0; offset < compressedPayload.Length;) {
                checkpointObserver?.Invoke(OfficeRasterEncodingCheckpoint.WebpCompressionBlock);
                cancellationToken.ThrowIfCancellationRequested();
                int count = Math.Min(LiteralStreamBufferSize, compressedPayload.Length - offset);
                destination.Write(compressedPayload, offset, count);
                cancellationToken.ThrowIfCancellationRequested();
                offset += count;
            }
        } else {
            WriteLiteralVp8lStream(image, destination, hasAlpha, payloadLength, cancellationToken, checkpointObserver);
        }
        if ((payloadLength & 1) != 0) destination.WriteByte(0);

        if (exif != null) {
            var exifHeader = new byte[8];
            WriteAscii(exifHeader, 0, "EXIF");
            WriteUInt32(exifHeader, 4, exif.Length);
            cancellationToken.ThrowIfCancellationRequested();
            destination.Write(exifHeader, 0, exifHeader.Length);
            cancellationToken.ThrowIfCancellationRequested();
            destination.Write(exif, 0, exif.Length);
            if ((exif.Length & 1) != 0) destination.WriteByte(0);
        }
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static bool IsVp8lStreamWorkingSetWithinLimit(OfficeRasterImage image, Stream destination,
        int payloadLength, long retainedPayloadBytes, byte[]? exif, int profileBytes, bool materializeOutput,
        long additionalRetainedManagedBytes, bool compressed) {
        try {
            int fileLength = checked(GetFileLength(payloadLength, exif?.Length ?? 0) + profileBytes);
            if (fileLength > OfficeRasterGuards.MaxEncodedBytes) return false;
            int firstPayloadWrite = compressed ? Math.Min(payloadLength, LiteralStreamBufferSize) : 1;
            int thirdWrite = compressed ? 0 : Math.Min(payloadLength - 1, LiteralStreamBufferSize);
            // The file header, the chunk header and then the profile in blocks are written one after another.
            int profileWrite = profileBytes == 0 ? 0 : Math.Min(profileBytes - 8 - (exif == null ? 18 : 0), 16384);
            int maximumBlock = Math.Max(Math.Min(payloadLength, LiteralStreamBufferSize), Math.Max(Math.Max(exif?.Length ?? 0, profileWrite), 8));
            long outputPeak = OfficeRasterOutput.TryGetMemoryStream(destination, out MemoryStream? memory)
                ? OfficeRasterOutput.GetMemoryStreamBlockWritePeakBytes(memory!, fileLength, materializeOutput,
                    maximumBlock, profileBytes > 0 ? 30 : exif == null ? 20 : 38,
                    profileBytes > 0 ? 8 : firstPayloadWrite, profileBytes > 0 ? profileWrite : thirdWrite) : 0L;
            long peak = checked(additionalRetainedManagedBytes + image.PixelBuffer.LongLength + 24L +
                retainedPayloadBytes + outputPeak + (exif?.LongLength ?? 0L) + 24L +
                (compressed ? 0L : LiteralStreamBufferSize + 24L) +
                (exif == null ? 20L : 38L + 8L + 24L) + 24L);
            return peak <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    private static void WriteLiteralVp8lStream(OfficeRasterImage image, Stream destination, bool hasAlpha,
        int payloadLength, CancellationToken cancellationToken,
        Action<OfficeRasterEncodingCheckpoint>? checkpointObserver) {
        byte[] pixels = image.PixelBuffer;
        destination.WriteByte(0x2F);
        using var writer = new StreamLsbBitWriter(destination);
        writer.WriteBits((uint)(image.Width - 1), 14);
        writer.WriteBits((uint)(image.Height - 1), 14);
        writer.WriteBits(hasAlpha ? 1U : 0U, 1);
        writer.WriteBits(0, 3);
        writer.WriteBits(0, 1);
        writer.WriteBits(0, 1);
        writer.WriteBits(0, 1);
        WriteLiteralTree(writer, 280);
        WriteLiteralTree(writer, 256);
        WriteLiteralTree(writer, 256);
        WriteLiteralTree(writer, 256);
        WriteSingleSymbolTree(writer);
        for (int offset = 0; offset < pixels.Length; offset += 4) {
            if ((offset & 0x3FFF) == 0) {
                checkpointObserver?.Invoke(OfficeRasterEncodingCheckpoint.WebpCompressionBlock);
                cancellationToken.ThrowIfCancellationRequested();
            }
            writer.WriteBits(ReverseByte(pixels[offset + 1]), 8);
            writer.WriteBits(ReverseByte(pixels[offset]), 8);
            writer.WriteBits(ReverseByte(pixels[offset + 2]), 8);
            writer.WriteBits(ReverseByte(pixels[offset + 3]), 8);
        }
        writer.Flush();
        if (writer.BytesWritten != payloadLength - 1) {
            throw new InvalidOperationException("The literal WebP payload length calculation is inconsistent.");
        }
    }

    private interface ILsbBitWriter {
        void WriteBits(uint value, int count);
        void Flush();
    }

    private sealed class StreamLsbBitWriter : ILsbBitWriter, IDisposable {
        private readonly Stream _destination;
        private byte[]? _output = new byte[LiteralStreamBufferSize];
        private int _outputCount;
        private ulong _buffer;
        private int _bitCount;

        internal StreamLsbBitWriter(Stream destination) {
            _destination = destination;
        }

        internal int BytesWritten { get; private set; }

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
            FlushOutput();
        }

        public void Dispose() {
            byte[]? output = _output;
            if (output == null) return;
            try {
                Flush();
            } finally {
                _output = null;
            }
        }

        private void WriteByte(byte value) {
            byte[] output = _output ?? throw new ObjectDisposedException(nameof(StreamLsbBitWriter));
            output[_outputCount++] = value;
            BytesWritten = checked(BytesWritten + 1);
            if (_outputCount == output.Length) FlushOutput();
        }

        private void FlushOutput() {
            if (_outputCount == 0) return;
            byte[] output = _output ?? throw new ObjectDisposedException(nameof(StreamLsbBitWriter));
            int count = _outputCount;
            // A cancellation-aware destination can reject the write. Retire the buffered
            // bytes before invoking it so Dispose cannot retry a full buffer and mask the
            // original cancellation with an index failure while unwinding.
            _outputCount = 0;
            _destination.Write(output, 0, count);
        }
    }
}
