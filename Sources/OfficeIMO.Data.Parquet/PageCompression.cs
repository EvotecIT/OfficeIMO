using OfficeIMO.Archives;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Data.Parquet;

internal static class PageCompression {
    internal static byte[] Decode(byte[] encoded, int codec, int expected, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (codec == 0) {
            if (encoded.Length != expected) throw Wire.Invalid("Incorrect uncompressed page size.");
            return encoded;
        }
        if (codec == 1) return Snappy.Decode(encoded, expected, token);
        if (codec == 7) return Lz4FrameDecoder.DecodeRaw(encoded, expected, token);
        if (codec != 2 && codec != 6) throw new NotSupportedException($"Parquet compression codec {codec} is unsupported.");

        using var source = Wire.View(encoded, 0, encoded.Length);
        using var destination = new MemoryStream(expected);
        var options = new ArchiveDecompressionOptions {
            MaxInputBytes = encoded.Length,
            MaxEntryBytes = Math.Max(1, expected),
            MaxExpandedBytes = Math.Max(1, expected),
            MaxWindowBytes = Math.Max(ArchiveDecompressionOptions.DefaultMaxWindowBytes, expected)
        };
        if (codec == 2) GZipArchive.Decompress(source, destination, options, cancellationToken: token);
        else ZstandardArchive.Decompress(source, destination, options, cancellationToken: token);
        if (destination.Length != expected) throw Wire.Invalid("Incorrect decompressed page size.");
        return destination.ToArray();
    }

    /// <summary>Compresses the first <paramref name="length"/> bytes into <paramref name="output"/>, which is cleared first.</summary>
    internal static void Encode(byte[] data, int length, ParquetCompression compression, MemoryStream output, CancellationToken token,
        int[]? snappyTable = null) {
        token.ThrowIfCancellationRequested();
        output.SetLength(0);
        if (compression == ParquetCompression.Snappy) {
            Snappy.Encode(data, length, output, token, snappyTable);
            return;
        }
        using var source = Wire.View(data, 0, length);
        if (compression == ParquetCompression.Gzip) GZipArchive.Compress(source, output, cancellationToken: token);
        else if (compression == ParquetCompression.Zstandard) ZstandardArchive.Compress(source, output, token);
        else throw new ArgumentOutOfRangeException(nameof(compression));
    }
}

internal static class Snappy {
    internal static byte[] Decode(byte[] data, int length, CancellationToken token) {
        int input;
        using (var header = Wire.View(data, 0, data.Length)) {
            if (Wire.VarUInt(header) != (ulong)length) throw Wire.Invalid("Snappy length does not match the page.");
            input = (int)header.Position;
        }
        var result = new byte[length];
        int end = data.Length;
        int position = 0;
        int checkpoint = 0;
        // Every element writes at least one byte, so checking cancellation by output progress bounds the work between checks.
        while (input < end) {
            if (position >= checkpoint) {
                token.ThrowIfCancellationRequested();
                checkpoint = position + 65536;
            }
            int tag = data[input++];
            int kind = tag & 3;
            if (kind == 0) {
                long literal = tag >> 2;
                if (literal >= 60) {
                    int width = (int)literal - 59;
                    if (width > end - input) throw Wire.Invalid("Unexpected end of input.");
                    literal = 0;
                    for (int i = 0; i < width; i++) literal |= (long)data[input + i] << (8 * i);
                    input += width;
                }
                if (literal >= length - position || literal >= end - input) throw Wire.Invalid("Snappy literal exceeds the page.");
                int count = (int)literal + 1;
                Buffer.BlockCopy(data, input, result, position, count);
                input += count;
                position += count;
            } else {
                int count;
                long offset;
                if (kind == 1) {
                    if (input >= end) throw Wire.Invalid("Unexpected end of input.");
                    count = ((tag >> 2) & 7) + 4;
                    offset = ((tag >> 5) << 8) | data[input++];
                } else if (kind == 2) {
                    if (end - input < 2) throw Wire.Invalid("Unexpected end of input.");
                    count = (tag >> 2) + 1;
                    offset = data[input] | (data[input + 1] << 8);
                    input += 2;
                } else {
                    if (end - input < 4) throw Wire.Invalid("Unexpected end of input.");
                    count = (tag >> 2) + 1;
                    offset = (uint)(data[input] | (data[input + 1] << 8) | (data[input + 2] << 16) | (data[input + 3] << 24));
                    input += 4;
                }
                if (offset == 0 || offset > position || count > length - position) throw Wire.Invalid("Snappy copy exceeds the page.");
                int from = position - (int)offset;
                if (offset >= count) {
                    Buffer.BlockCopy(result, from, result, position, count);
                    position += count;
                } else {
                    // An overlapping copy repeats the last offset bytes, so it must run forwards one byte at a time.
                    for (int i = 0; i < count; i++) result[position++] = result[from + i];
                }
            }
        }
        if (position != length) throw Wire.Invalid("Incomplete Snappy block.");
        return result;
    }

    internal const int TableSize = 1 << 14;

    /// <summary>
    /// Compresses the first <paramref name="length"/> bytes of <paramref name="data"/> into <paramref name="output"/>, which
    /// must be empty; a caller encoding many pages can pass the same table to every call.
    /// </summary>
    internal static void Encode(byte[] data, int length, MemoryStream output, CancellationToken token, int[]? table = null) {
        // A block never grows beyond its length plus one literal header per 60 bytes and the length prefix.
        long bound = 32L + length + length / 6;
        if (output.Capacity < bound) output.Capacity = (int)Math.Min(bound, int.MaxValue);
        // Only this page's bound is exposed: extending to the retained capacity would clear all of it on every page.
        output.SetLength((int)Math.Min(bound, int.MaxValue));
        byte[] buffer = output.GetBuffer();
        int at = 0;
        for (uint rest = (uint)length; ; rest >>= 7) {
            if (rest < 128) {
                buffer[at++] = (byte)rest;
                break;
            }
            buffer[at++] = (byte)(rest | 128);
        }
        if (length < 4) {
            at = Literal(buffer, at, data, 0, length);
            output.SetLength(at);
            return;
        }
        int[] previous;
        if (table is { Length: TableSize }) {
            Array.Clear(table, 0, table.Length);
            previous = table;
        } else {
            previous = new int[TableSize];
        }
        int anchor = 0;
        int offset = 0;
        int checkpoint = 0;
        // After 32 misses in a row each step grows by one byte, so data that doesn't compress is crossed quickly.
        int skip = 32;
        while (offset <= length - 4) {
            if (offset >= checkpoint) {
                token.ThrowIfCancellationRequested();
                checkpoint = offset + 65536;
            }
            uint word = Word(data, offset);
            int slot = (int)(unchecked(word * 0x9E3779B1U) >> 18);
            int match = previous[slot] - 1;
            previous[slot] = offset + 1;
            if (match < 0 || offset - match > ushort.MaxValue || Word(data, match) != word) {
                offset += skip++ >> 5;
                continue;
            }
            skip = 32;

            at = Literal(buffer, at, data, anchor, offset - anchor);
            int distance = offset - match;
            int matched = 4;
            while (offset + matched < length && data[match + matched] == data[offset + matched]) matched++;
            offset += matched;
            anchor = offset;
            while (matched > 0) {
                // Keep at least four bytes for the last copy, which a copy can't be shorter than.
                int take = matched > 64 ? (matched - 64 < 4 ? 60 : 64) : matched;
                if (take <= 11 && distance < 2048) {
                    buffer[at++] = (byte)(1 | ((take - 4) << 2) | ((distance >> 8) << 5));
                    buffer[at++] = (byte)distance;
                } else {
                    buffer[at++] = (byte)(2 | ((take - 1) << 2));
                    buffer[at++] = (byte)distance;
                    buffer[at++] = (byte)(distance >> 8);
                }
                matched -= take;
            }
        }
        at = Literal(buffer, at, data, anchor, length - anchor);
        output.SetLength(at);
    }

    private static uint Word(byte[] data, int index) =>
        (uint)data[index] | ((uint)data[index + 1] << 8) | ((uint)data[index + 2] << 16) | ((uint)data[index + 3] << 24);

    private static int Literal(byte[] buffer, int at, byte[] data, int offset, int count) {
        if (count == 0) return at;
        int stored = count - 1;
        if (stored < 60) {
            buffer[at++] = (byte)(stored << 2);
        } else {
            int bytes = (Encodings.Width(stored) + 7) / 8;
            buffer[at++] = (byte)((59 + bytes) << 2);
            for (int i = 0; i < bytes; i++) buffer[at++] = (byte)(stored >> (8 * i));
        }
        Buffer.BlockCopy(data, offset, buffer, at, count);
        return at + count;
    }
}
