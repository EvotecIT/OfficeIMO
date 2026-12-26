using System.IO.Compression;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

internal static partial class OfficePngReader {
    internal static bool TryReadSize(byte[] bytes, out int width, out int height) {
        width = height = 0;
        if (bytes.Length < 45) return false;
        for (int index = 0; index < Signature.Length; index++) if (bytes[index] != Signature[index]) return false;
        if (ReadBigEndianInt32(bytes, 8) != 13 || Encoding.ASCII.GetString(bytes, 12, 4) != "IHDR") return false;
        width = ReadBigEndianInt32(bytes, 16);
        height = ReadBigEndianInt32(bytes, 20);
        return width > 0 && height > 0;
    }

    /// <summary>
    /// Decodes a still, non-interlaced PNG at one decoded pixel per <paramref name="reduction"/> by
    /// <paramref name="reduction"/> source pixels. Rows are inflated one at a time and averaged with their opacity as weight.
    /// </summary>
    internal static bool TryDecodeReduced(byte[] bytes, int reduction, CancellationToken cancellationToken, out OfficeRasterImage? image) =>
        OfficePngContainerValidator.TryValidate(bytes, cancellationToken, int.MaxValue, long.MaxValue,
            out _, out _, out _, limitPayload: false)
            ? TryDecodeRows(bytes, reduction, cancellationToken, retainedManagedBytes: 0L, out image)
            : (image = null) != null;

    /// <summary>
    /// Whether the inflated rows of a non-interlaced picture are too large to be held next to its pixels, so that they have to be read
    /// one at a time. The caller validates the container.
    /// </summary>
    private static bool NeedsRowDecoding(byte[] bytes, long retainedManagedBytes) {
        if (!TryReadSize(bytes, out int width, out int height) || bytes[28] != 0 || retainedManagedBytes < 0L ||
            !IsSupportedColorLayout(bytes[25], bytes[24], new byte[3]) || !OfficeRasterGuards.TryEnsurePixelCount(width, height, out _)) return false;
        long stride = ((long)width * GetBitsPerPixel(bytes[25], bytes[24]) + 7L) / 8L;
        long rows = (stride + 1L) * height;
        if (rows > OfficeRasterGuards.MaxEncodedBytes) return true;
        long compressed = 0L, colors = 0L;
        for (long offset = Signature.Length; offset <= bytes.Length - 12;) {
            int length = ReadBigEndianInt32(bytes, (int)offset);
            if (length < 0) return false;
            string type = Encoding.ASCII.GetString(bytes, (int)offset + 4, 4);
            if (type == "IDAT") compressed += length; else if (type is "PLTE" or "tRNS") colors += length;
            offset += 12L + length;
        }
        return !IsDecodeWorkingSetWithinLimit(bytes.LongLength, compressed, 0L, width, height, (int)stride, rows, colors, 0L,
                includeRgbaOutput: true, retainedManagedBytes);
    }

    private static bool TryDecodeRows(byte[] bytes, int reduction, CancellationToken cancellationToken, long retainedManagedBytes,
        out OfficeRasterImage? image) {
        image = null;
        if (!TryReadSize(bytes, out int width, out int height)) return false;
        int bitDepth = bytes[24], colorType = bytes[25];
        if (bytes[26] != 0 || bytes[27] != 0 || bytes[28] != 0) return false;
        byte[]? palette = null, transparency = null;
        // Counted first, so the list never has to grow: a file can consist of millions of tiny chunks.
        int chunks = 0;
        for (long at = Signature.Length; at <= bytes.Length - 12; at += 12L + ReadBigEndianInt32(bytes, (int)at)) {
            if (ReadBigEndianInt32(bytes, (int)at) < 0) return false;
            if (bytes[at + 4] == 'I' && bytes[at + 5] == 'D') chunks++;
        }
        if (chunks * 8L > OfficeRasterGuards.MaxDecodedBytes) return false;
        var data = new List<(int Offset, int Length)>(chunks);
        int offset = Signature.Length;
        while (bytes.Length - offset >= 12) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = ReadBigEndianInt32(bytes, offset);
            if (length < 0 || length > bytes.Length - offset - 12) return false;
            string type = Encoding.ASCII.GetString(bytes, offset + 4, 4);
            if (type == "acTL") return false;
            if (type == "PLTE" || type == "tRNS") {
                if (length > 768) return false;
                var chunk = new byte[length];
                Buffer.BlockCopy(bytes, offset + 8, chunk, 0, length);
                if (type == "PLTE") palette = chunk; else transparency = chunk;
            } else if (type == "IDAT") {
                if (length > 0) data.Add((offset + 8, length));
            } else if (type == "IEND") {
                break;
            }
            offset += 12 + length;
        }
        if (!IsSupportedColorLayout(colorType, bitDepth, palette) || !TryRemoveZlibFrame(bytes, data, out uint expectedChecksum)) return false;

        int bitsPerPixel = GetBitsPerPixel(colorType, bitDepth);
        int bytesPerPixel = Math.Max(1, (bitsPerPixel + 7) / 8);
        int stride = OfficeRasterGuards.EnsureByteCount(((long)width * bitsPerPixel + 7L) / 8L, "PNG scanline dimensions exceed size limits.");
        int outputWidth = (int)OfficeRasterReducedDecoder.ReducedLength(width, reduction);
        int outputHeight = (int)OfficeRasterReducedDecoder.ReducedLength(height, reduction);
        // The image, the list of data chunks and two filter rows are held together. A reduced image also needs one expanded row and its
        // sums. The file counts when it is read at full size; reduced ones may be larger than the limit.
        long workingBytes = reduction == 1 ? bytes.LongLength + retainedManagedBytes + 64L * 1024L : width * 4L + outputWidth * 32L;
        if ((long)outputWidth * outputHeight * 4L + stride * 2L + data.Capacity * 8L + workingBytes > OfficeRasterGuards.MaxDecodedBytes) return false;
        using var source = new ImageDataStream(bytes, data);
        // The same rules as for a picture whose rows are inflated at once: exactly these rows and nothing after them.
        if (reduction == 1 && !OfficeDeflateStreamValidator.TryValidateExact(source, (stride + 1L) * height, cancellationToken)) return false;
        var result = new OfficeRasterImage(outputWidth, outputHeight);
        var row = reduction == 1 ? result : new OfficeRasterImage(width, 1);
        // Color sums are weighted by alpha; the fourth entry of each group holds the sum of the alpha itself.
        var sums = reduction == 1 ? Array.Empty<long>() : new long[checked(outputWidth * 4)];
        byte[] previous = new byte[stride], current = new byte[stride], output = result.PixelBuffer;
        using var inflater = new DeflateStream(source, CompressionMode.Decompress);
        uint checksum = OfficeAdler32.Begin();
        for (int y = 0; y < height; y++) {
            if ((y & 31) == 0) cancellationToken.ThrowIfCancellationRequested();
            int filter = inflater.ReadByte();
            if (filter < 0) return false;
            for (int read = 0; read < stride;) {
                int count = inflater.Read(current, read, stride - read);
                if (count <= 0) return false;
                read += count;
            }
            checksum = OfficeAdler32.Append(OfficeAdler32.AppendByte(checksum, (byte)filter), current, 0, stride);
            if (reduction == 1) {
                Unfilter(current, previous, bytesPerPixel, filter, cancellationToken);
                ExpandScanline(current, width, y, colorType, bitDepth, palette, transparency, result, cancellationToken);
                (previous, current) = (current, previous);
                continue;
            }
            Unfilter(current, previous, bytesPerPixel, filter, cancellationToken);
            ExpandScanline(current, width, 0, colorType, bitDepth, palette, transparency, row, cancellationToken);
            AddRow(row.PixelBuffer, width, reduction, sums);
            (previous, current) = (current, previous);
            int rows = y % reduction + 1;
            if (rows == reduction || y == height - 1) {
                WriteReducedRow(sums, width, reduction, rows, output, y / reduction * outputWidth * 4);
                Array.Clear(sums, 0, sums.Length);
            }
        }
        if (inflater.ReadByte() >= 0 || checksum != expectedChecksum) return false;
        image = result;
        return true;
    }

    // Checks the zlib header, reads the checksum at the end and leaves only the Deflate data between them. Chunks can split both.
    private static bool TryRemoveZlibFrame(byte[] bytes, List<(int Offset, int Length)> data, out uint checksum) {
        checksum = 0;
        long total = 0L;
        foreach ((int _, int length) in data) total += length;
        if (total < 6L) return false;
        int header = 0;
        for (int chunk = 0, left = 2; left > 0; chunk++) {
            for (; left > 0 && data[chunk].Length > 0; left--) {
                header = header << 8 | bytes[data[chunk].Offset];
                data[chunk] = (data[chunk].Offset + 1, data[chunk].Length - 1);
            }
        }
        for (int chunk = data.Count - 1, shift = 0; shift < 32; chunk--) {
            for (; shift < 32 && data[chunk].Length > 0; shift += 8) {
                data[chunk] = (data[chunk].Offset, data[chunk].Length - 1);
                checksum |= (uint)bytes[data[chunk].Offset + data[chunk].Length] << shift;
            }
        }
        return OfficeZlibCodec.IsSupportedHeader(header >> 8, header & 0xFF);
    }

    private static void AddRow(byte[] pixels, int width, int reduction, long[] sums) {
        int source = 0;
        for (int x = 0, target = 0; x < width; target += 4) {
            int end = Math.Min(width, x + reduction);
            long red = 0L, green = 0L, blue = 0L, opacity = 0L;
            for (; x < end; x++, source += 4) {
                int alpha = pixels[source + 3];
                if (alpha == 0) continue;
                red += pixels[source] * alpha;
                green += pixels[source + 1] * alpha;
                blue += pixels[source + 2] * alpha;
                opacity += alpha;
            }
            sums[target] += red;
            sums[target + 1] += green;
            sums[target + 2] += blue;
            sums[target + 3] += opacity;
        }
    }

    private static void WriteReducedRow(long[] sums, int width, int reduction, int rows, byte[] output, int target) {
        for (int index = 0, x = 0; index < sums.Length; index += 4, x += reduction, target += 4) {
            long opacity = sums[index + 3];
            if (opacity == 0L) continue;
            long pixels = (long)Math.Min(reduction, width - x) * rows;
            output[target] = (byte)((sums[index] + opacity / 2L) / opacity);
            output[target + 1] = (byte)((sums[index + 1] + opacity / 2L) / opacity);
            output[target + 2] = (byte)((sums[index + 2] + opacity / 2L) / opacity);
            output[target + 3] = (byte)((opacity + pixels / 2L) / pixels);
        }
    }

    /// <summary>Reads the image data chunks of a PNG as one stream without joining them.</summary>
    private sealed class ImageDataStream : Stream {
        private readonly byte[] _bytes;
        private readonly List<(int Offset, int Length)> _chunks;
        private int _chunk;
        private int _position;
        private readonly long _length;
        private long _offset;

        internal ImageDataStream(byte[] bytes, List<(int Offset, int Length)> chunks) {
            _bytes = bytes;
            _chunks = chunks;
            foreach ((int _, int size) in chunks) _length += size;
        }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;

        public override long Length => _length;

        public override long Position {
            get => _offset;
            set {
                if (value == _offset) return;
                if (value < 0L || value > _length) throw new ArgumentOutOfRangeException(nameof(value));
                // Walks from the current chunk, because readers step back a few bytes at every refill.
                long position = _position + value - _offset;
                while (position < 0L) position += _chunks[--_chunk].Length;
                while (_chunk < _chunks.Count && position >= _chunks[_chunk].Length) position -= _chunks[_chunk++].Length;
                _position = (int)position;
                _offset = value;
            }
        }

        public override int Read(byte[] buffer, int offset, int count) {
            int read = 0;
            while (read < count && _chunk < _chunks.Count) {
                (int start, int length) = _chunks[_chunk];
                int available = Math.Min(count - read, length - _position);
                Buffer.BlockCopy(_bytes, start + _position, buffer, offset + read, available);
                read += available;
                _position += available;
                if (_position < length) continue;
                _chunk++;
                _position = 0;
            }
            _offset += read;
            return read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) =>
            Position = offset + (origin == SeekOrigin.Begin ? 0L : origin == SeekOrigin.Current ? Position : Length);
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
