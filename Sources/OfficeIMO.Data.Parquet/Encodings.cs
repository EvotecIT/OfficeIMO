namespace OfficeIMO.Data.Parquet;

internal static partial class Encodings {
    internal static int Width(int largest) {
        int width = 0;
        for (; largest > 0; largest >>= 1) width++;
        return width;
    }

    internal static int[] Levels(Stream stream, int maximum, int count, int encoding, int? length) {
        // Every level of a column without levels is zero, so none are stored: callers use the page's value count.
        if (maximum == 0) {
            if (length.GetValueOrDefault() != 0) throw Wire.Invalid("Unexpected levels on a required column.");
            return Array.Empty<int>();
        }
        int width = Width(maximum);
        if (encoding == 4) {
            var bytes = Wire.Bytes(stream, checked((int)(((long)width * count + 7) / 8)));
            var levels = new int[count];
            long bit = 0;
            for (int i = 0; i < levels.Length; i++) {
                int value = 0;
                for (int j = 0; j < width; j++, bit++)
                    value = (value << 1) | ((bytes[bit / 8] >> (7 - (int)(bit % 8))) & 1);
                if (value > maximum) throw Wire.Invalid("Invalid level.");
                levels[i] = value;
            }
            return levels;
        }
        if (encoding != 3) throw new NotSupportedException($"Parquet level encoding {encoding} is unsupported.");
        return ReadSizedHybrid(stream, width, count, maximum, length);
    }

    internal static int[] ReadSizedHybrid(Stream stream, int width, int count, int maximum, int? length = null) {
        int size = length ?? Wire.Count(Wire.ReadUInt(stream, 4), int.MaxValue);
        long end = stream.Position + size;
        if (size < 0 || end > stream.Length) throw Wire.Invalid("Invalid RLE section length.");
        byte[] section = Wire.Bytes(stream, size);
        var values = Hybrid(section, width, count, maximum, out int used);
        if (used != size) throw Wire.Invalid("Trailing bytes in an RLE section.");
        return values;
    }

    /// <summary>Decodes hybrid runs that fill the rest of a value stream, such as dictionary indices.</summary>
    internal static int[] HybridToEnd(Stream stream, int width, int count, int maximum) {
        byte[] rest = Wire.Bytes(stream, checked((int)(stream.Length - stream.Position)));
        var values = Hybrid(rest, width, count, maximum, out int used);
        if (used != rest.Length) throw Wire.Invalid("Trailing bytes in a value stream.");
        return values;
    }

    private static int[] Hybrid(byte[] data, int width, int count, int maximum, out int used) {
        if (width < 0 || width > 32) throw Wire.Invalid("Invalid RLE bit width.");
        var result = new int[count];
        int valueBytes = (width + 7) / 8;
        int position = 0;
        int offset = 0;
        while (offset < count) {
            ulong header = VarUInt(data, ref position);
            int length = Wire.Count(header >> 1, int.MaxValue);
            if (length == 0) throw Wire.Invalid("Empty RLE run.");
            if ((header & 1) == 0) {
                if (length > count - offset) throw Wire.Invalid("RLE run exceeds its value count.");
                if (data.Length - position < valueBytes) throw Wire.Invalid("Unexpected end of input.");
                ulong raw = 0;
                for (int i = 0; i < valueBytes; i++) raw |= (ulong)data[position++] << (8 * i);
                int value = Wire.Count(raw, maximum);
                int end = offset + length;
                while (offset < end) result[offset++] = value;
            } else {
                long packedCount = (long)length * 8;
                if (packedCount > count - offset + 7L) throw Wire.Invalid("Excess padding in a bit-packed run.");
                int byteCount = checked(length * width);
                if (byteCount > data.Length - position) throw Wire.Invalid("A byte range exceeds the available input.");
                int end = Math.Min(count, offset + (int)packedCount);
                if (width <= 8) {
                    // Eight values fill exactly width bytes, so each group is one little-endian word of at most 8 bytes.
                    int mask = (1 << width) - 1;
                    bool fits = maximum >= mask;
                    int at = position;
                    while (offset < end) {
                        ulong group = 0;
                        for (int i = 0; i < width; i++) group |= (ulong)data[at + i] << (8 * i);
                        at += width;
                        int take = Math.Min(8, end - offset);
                        for (int i = 0; i < take; i++) {
                            int value = (int)(group >> (i * width)) & mask;
                            result[offset++] = fits ? value : Wire.Count((ulong)value, maximum);
                        }
                    }
                } else {
                    long bit = (long)position * 8;
                    while (offset < end) result[offset++] = Wire.Count(Unpack(data, ref bit, width), maximum);
                }
                position += byteCount;
            }
        }
        used = position;
        return result;
    }

    private static ulong VarUInt(byte[] data, ref int position) {
        ulong result = 0;
        for (int shift = 0; shift < 64; shift += 7) {
            if (position >= data.Length) throw Wire.Invalid("Unexpected end of input.");
            int value = data[position++];
            if (shift == 63 && value > 1) throw Wire.Invalid("An integer overflows 64 bits.");
            result |= (ulong)(value & 127) << shift;
            if (value < 128) return result;
        }
        throw Wire.Invalid("Invalid variable-length integer.");
    }

    private static void UnpackRun(byte[] bytes, long bit, int width, ulong[] output, int count) {
        if (width == 0) {
            Array.Clear(output, 0, count);
            return;
        }
        for (int i = 0; i < count; i++) output[i] = Unpack(bytes, ref bit, width);
    }

    // Least-significant bits first, shared by hybrid runs and delta miniblocks.
    private static ulong Unpack(byte[] bytes, ref long bit, int width) {
        long first = bit >> 3;
        // One unaligned little-endian word holds the value whenever it spans at most eight bytes inside the buffer.
        if (width <= 56 && first + 8 <= bytes.Length) {
            ulong word = (ulong)bytes[first] | ((ulong)bytes[first + 1] << 8) | ((ulong)bytes[first + 2] << 16) | ((ulong)bytes[first + 3] << 24)
                | ((ulong)bytes[first + 4] << 32) | ((ulong)bytes[first + 5] << 40) | ((ulong)bytes[first + 6] << 48) | ((ulong)bytes[first + 7] << 56);
            ulong result = (word >> (int)(bit & 7)) & ((1UL << width) - 1);
            bit += width;
            return result;
        }
        ulong value = 0;
        for (int shift = 0; shift < width;) {
            int inByte = (int)(bit & 7);
            int take = Math.Min(8 - inByte, width - shift);
            value |= (ulong)((bytes[bit >> 3] >> inByte) & ((1 << take) - 1)) << shift;
            bit += take;
            shift += take;
        }
        return value;
    }

    internal static void WriteLevels(MemoryStream output, int[] values, int count, int maximum) {
        if (maximum == 0) return;
        long start = output.Position;
        Wire.WriteUInt(output, 0, 4);
        WriteHybrid(output, values, count, Width(maximum));
        long end = output.Position;
        output.Position = start;
        Wire.WriteUInt(output, (ulong)(end - start - 4), 4);
        output.Position = end;
    }

    // Repeats of eight or more become RLE runs; everything else is bit-packed in groups of eight,
    // so changing values cost their bit width instead of a run header and whole bytes each.
    internal static void WriteHybrid(Stream output, int[] values, int count, int width) {
        int offset = 0;
        while (offset < count) {
            int run = RunLength(values, count, offset);
            if (run >= 8 || width == 0) {
                Wire.VarUInt(output, (ulong)run << 1);
                Wire.WriteUInt(output, (ulong)values[offset], (width + 7) / 8);
                offset += run;
                continue;
            }
            int start = offset;
            int groups = 0;
            do {
                offset = Math.Min(count, offset + 8);
                groups++;
            } while (offset < count && RunLength(values, count, offset) < 8);
            Wire.VarUInt(output, ((ulong)groups << 1) | 1);
            WritePacked(output, values, start, offset, groups * 8, width);
        }
    }

    /// <summary>Returns the number of bytes <see cref="WriteHybrid"/> writes for the same values.</summary>
    internal static long HybridLength(int[] values, int count, int width) {
        long length = 0;
        int valueBytes = (width + 7) / 8;
        int offset = 0;
        while (offset < count) {
            int run = RunLength(values, count, offset);
            if (run >= 8 || width == 0) {
                length += VarUIntLength((ulong)run << 1) + valueBytes;
                offset += run;
                continue;
            }
            int groups = 0;
            do {
                offset = Math.Min(count, offset + 8);
                groups++;
            } while (offset < count && RunLength(values, count, offset) < 8);
            length += VarUIntLength(((ulong)groups << 1) | 1) + (long)groups * width;
        }
        return length;
    }

    private static int VarUIntLength(ulong value) {
        int bytes = 1;
        while ((value >>= 7) != 0) bytes++;
        return bytes;
    }

    private static int RunLength(int[] values, int count, int offset) {
        int value = values[offset];
        int end = offset + 1;
        while (end < count && values[end] == value) end++;
        return end - offset;
    }

    private static void WritePacked(Stream output, int[] values, int start, int end, int slots, int width) {
        ulong buffer = 0;
        int bits = 0;
        for (int i = 0; i < slots; i++) {
            ulong value = start + i < end ? (uint)values[start + i] : 0UL;
            buffer |= value << bits;
            bits += width;
            while (bits >= 8) {
                output.WriteByte((byte)buffer);
                buffer >>= 8;
                bits -= 8;
            }
        }
    }

    internal const int DeltaBlockSize = 128;
    internal const int DeltaMiniblocks = 4;

    /// <summary>Writes DELTA_BINARY_PACKED values. Deltas wrap at the physical width, as readers add them back with the same wrap.</summary>
    internal static void WriteDelta(Stream output, long[] values, int count, bool int32) {
        const int miniSize = DeltaBlockSize / DeltaMiniblocks;
        Wire.VarUInt(output, DeltaBlockSize);
        Wire.VarUInt(output, DeltaMiniblocks);
        Wire.VarUInt(output, (ulong)count);
        Wire.ZigZag(output, count == 0 ? 0 : values[0]);
        var deltas = new long[DeltaBlockSize];
        var widths = new byte[DeltaMiniblocks];
        for (int start = 1; start < count; start += DeltaBlockSize) {
            int blockCount = Math.Min(DeltaBlockSize, count - start);
            long minimum = long.MaxValue;
            for (int i = 0; i < blockCount; i++) {
                long delta = int32 ? unchecked((int)values[start + i] - (int)values[start + i - 1]) : unchecked(values[start + i] - values[start + i - 1]);
                deltas[i] = delta;
                if (delta < minimum) minimum = delta;
            }
            int miniblocks = (blockCount + miniSize - 1) / miniSize;
            for (int m = 0; m < DeltaMiniblocks; m++) {
                ulong largest = 0;
                for (int i = m * miniSize; m < miniblocks && i < Math.Min(blockCount, (m + 1) * miniSize); i++) {
                    ulong packed = Relative(deltas[i], minimum, int32);
                    if (packed > largest) largest = packed;
                }
                int width = 0;
                for (; largest != 0; largest >>= 1) width++;
                widths[m] = (byte)width;
            }
            Wire.ZigZag(output, minimum);
            output.Write(widths, 0, widths.Length);
            for (int m = 0; m < miniblocks; m++) {
                int width = widths[m];
                ulong buffer = 0;
                int bits = 0;
                for (int i = m * miniSize; i < (m + 1) * miniSize; i++) {
                    ulong value = i < blockCount ? Relative(deltas[i], minimum, int32) : 0;
                    // Up to seven pending bits plus a 64-bit value can exceed the buffer, so spill in two steps.
                    int low = Math.Min(width, 64 - bits);
                    if (low > 0) buffer |= (low == 64 ? value : value & ((1UL << low) - 1)) << bits;
                    bits += low;
                    while (bits >= 8) {
                        output.WriteByte((byte)buffer);
                        buffer >>= 8;
                        bits -= 8;
                    }
                    if (low < width) {
                        buffer |= (value >> low) << bits;
                        bits += width - low;
                        while (bits >= 8) {
                            output.WriteByte((byte)buffer);
                            buffer >>= 8;
                            bits -= 8;
                        }
                    }
                }
            }
        }
    }

    private static ulong Relative(long delta, long minimum, bool int32) =>
        int32 ? unchecked((uint)((int)delta - (int)minimum)) : unchecked((ulong)(delta - minimum));

    internal static int FixedWidth(ParquetField field) => field.Physical switch {
        1 or 4 => 4, 2 or 5 => 8, 3 => 12, 7 => field.Length, _ => 0
    };

    internal static object ReadPlain(Stream stream, ParquetField field) => field.Physical switch {
        1 => (object)unchecked((int)Wire.ReadUInt(stream, 4)),
        2 => unchecked((long)Wire.ReadUInt(stream, 8)),
        4 => ReadSingle((uint)Wire.ReadUInt(stream, 4)),
        5 => BitConverter.Int64BitsToDouble(unchecked((long)Wire.ReadUInt(stream, 8))),
        6 => Wire.Bytes(stream, Wire.Count(Wire.ReadUInt(stream, 4), int.MaxValue)),
        3 or 7 => Wire.Bytes(stream, FixedWidth(field)),
        _ => throw Wire.Invalid("Unsupported PLAIN value.")
    };

    internal static void WritePlain(Stream stream, ParquetField field, object value, bool statistic = false) {
        switch (field.Physical) {
            case 0: stream.WriteByte((bool)value ? (byte)1 : (byte)0); break;
            case 1: Wire.WriteUInt(stream, unchecked((uint)(int)value), 4); break;
            case 2: Wire.WriteUInt(stream, unchecked((ulong)(long)value), 8); break;
            case 4: Wire.WriteUInt(stream, WriteSingle((float)value), 4); break;
            case 5: Wire.WriteUInt(stream, unchecked((ulong)BitConverter.DoubleToInt64Bits((double)value)), 8); break;
            case 6:
            case 7:
                byte[] bytes = (byte[])value;
                if (field.Physical == 7 && field.Length != bytes.Length) throw new ArgumentException("Fixed-length value has the wrong width.");
                if (field.Physical == 6 && !statistic) Wire.WriteUInt(stream, (uint)bytes.Length, 4);
                stream.Write(bytes, 0, bytes.Length);
                break;
            default: throw new NotSupportedException("Unsupported PLAIN value.");
        }
    }

    private static float ReadSingle(uint bits) => BitConverter.ToSingle(BitConverter.GetBytes(bits), 0);
    private static uint WriteSingle(float value) => BitConverter.ToUInt32(BitConverter.GetBytes(value), 0);
}
