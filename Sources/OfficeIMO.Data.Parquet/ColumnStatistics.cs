using System.Numerics;

namespace OfficeIMO.Data.Parquet;

internal static class ColumnStatistics {
    internal static Compact Build(ColumnBuffer chunk, int nulls, CancellationToken token) {
        var result = new Compact().Put(3, (long)nulls);
        int minimum = -1, maximum = -1;
        for (int i = 0; i < chunk.Count; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            if (chunk.Physical == 4 && float.IsNaN(chunk.Singles![i]) || chunk.Physical == 5 && double.IsNaN(chunk.Doubles![i])) continue;
            if (minimum < 0 || Compare(chunk, i, minimum) < 0) minimum = i;
            if (maximum < 0 || Compare(chunk, i, maximum) > 0) maximum = i;
        }
        if (minimum >= 0) {
            object low = chunk.Box(minimum), high = chunk.Box(maximum);
            if (low is float a && a == 0) low = -0.0f;
            if (low is double b && b == 0) low = -0.0;
            if (high is float c && c == 0) high = 0.0f;
            if (high is double d && d == 0) high = 0.0;
            ParquetField field = chunk.Leaf.Field;
            // Keep individual footer fields bounded even when a value fills a page.
            if (low is not byte[] min || min.Length <= 4096) result.Put(6, Encode(field, low)).Put(8, true);
            if (high is not byte[] max || max.Length <= 4096) result.Put(5, Encode(field, high)).Put(7, true);
        }
        return result;
    }

    private static byte[] Encode(ParquetField field, object value) {
        using var buffer = new MemoryStream();
        Encodings.WritePlain(buffer, field, value, statistic: true);
        return buffer.ToArray();
    }

    private static int Compare(ColumnBuffer chunk, int left, int right) {
        ParquetField field = chunk.Leaf.Field;
        switch (chunk.Physical) {
            case 0: return chunk.Booleans![left].CompareTo(chunk.Booleans[right]);
            case 1:
                return field.Type == ParquetType.UInt32
                    ? unchecked((uint)chunk.Int32s![left]).CompareTo(unchecked((uint)chunk.Int32s[right]))
                    : chunk.Int32s![left].CompareTo(chunk.Int32s[right]);
            case 2:
                return field.Type == ParquetType.UInt64
                    ? unchecked((ulong)chunk.Int64s![left]).CompareTo(unchecked((ulong)chunk.Int64s[right]))
                    : chunk.Int64s![left].CompareTo(chunk.Int64s[right]);
            case 4: return chunk.Singles![left].CompareTo(chunk.Singles[right]);
            case 5: return chunk.Doubles![left].CompareTo(chunk.Doubles[right]);
        }
        byte[] first = chunk.Bytes![left], second = chunk.Bytes[right];
        if (Values.IsWideTimestamp(field)) return new BigInteger(first).CompareTo(new BigInteger(second));
        if (field.Type == ParquetType.Decimal)
            return Values.BigEndianInteger(first).CompareTo(Values.BigEndianInteger(second));
        for (int i = 0; i < Math.Min(first.Length, second.Length); i++)
            if (first[i] != second[i]) return first[i].CompareTo(second[i]);
        return first.Length.CompareTo(second.Length);
    }
}

/// <summary>Writes PLAIN values straight from a chunk's typed array.</summary>
internal static class PlainValues {
    internal static void Write(Stream output, ColumnBuffer chunk, int start, int count, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        // A page of nulls has no values, and a chunk that has only seen nulls has no value array yet.
        if (count == 0) return;
        switch (chunk.Physical) {
            case 0:
                int packed = 0, bit = 0;
                for (int i = 0; i < count; i++) {
                    if (chunk.Booleans![start + i]) packed |= 1 << bit;
                    if (++bit == 8) {
                        output.WriteByte((byte)packed);
                        packed = bit = 0;
                    }
                }
                if (bit > 0) output.WriteByte((byte)packed);
                return;
            case 1: WriteFixed(output, chunk.Int32s!, start, count, 4); return;
            case 2: WriteFixed(output, chunk.Int64s!, start, count, 8); return;
            case 4: WriteFixed(output, chunk.Singles!, start, count, 4); return;
            case 5: WriteFixed(output, chunk.Doubles!, start, count, 8); return;
        }
        for (int i = 0; i < count; i++) {
            if ((i & 4095) == 4095) token.ThrowIfCancellationRequested();
            WriteOne(output, chunk, start + i);
        }
    }

    internal static void WriteOne(Stream output, ColumnBuffer chunk, int index) {
        switch (chunk.Physical) {
            case 1: Wire.WriteUInt(output, unchecked((uint)chunk.Int32s![index]), 4); break;
            case 2: Wire.WriteUInt(output, unchecked((ulong)chunk.Int64s![index]), 8); break;
            case 4: Wire.WriteUInt(output, unchecked((uint)ChunkDictionary.SingleBits(chunk.Singles![index])), 4); break;
            case 5: Wire.WriteUInt(output, unchecked((ulong)BitConverter.DoubleToInt64Bits(chunk.Doubles![index])), 8); break;
            case 6:
                byte[] value = chunk.Bytes![index];
                Wire.WriteUInt(output, (uint)value.Length, 4);
                output.Write(value, 0, value.Length);
                break;
            case 7:
                byte[] fixedValue = chunk.Bytes![index];
                output.Write(fixedValue, 0, fixedValue.Length);
                break;
            default: throw new NotSupportedException("Unsupported PLAIN value.");
        }
    }

    // Parquet stores fixed-width values little-endian, which is the in-memory layout on little-endian machines.
    // A memory stream receives the values straight into its buffer.
    private static void WriteFixed(Stream output, Array values, int start, int count, int width) {
        int length = count * width;
        byte[] bytes;
        int at;
        if (output is MemoryStream memory) {
            at = (int)memory.Position;
            memory.SetLength(checked(at + length));
            bytes = memory.GetBuffer();
        } else {
            at = 0;
            bytes = new byte[length];
        }
        Buffer.BlockCopy(values, start * width, bytes, at, length);
        if (!BitConverter.IsLittleEndian)
            for (int i = at; i < at + length; i += width) Array.Reverse(bytes, i, width);
        if (output is MemoryStream filled) filled.Position = at + length;
        else output.Write(bytes, 0, length);
    }
}

/// <summary>A chunk's dictionary page and the dictionary index of each of its present values.</summary>
/// <remarks>The page and index map live in the writer's <see cref="DictionaryScratch"/> until the next chunk is built.</remarks>
internal sealed class ChunkDictionary {
    private readonly int[] _map;

    private ChunkDictionary(int count, byte[] page, int pageLength, int[] map, int covered) {
        Count = count;
        Page = page;
        PageLength = pageLength;
        _map = map;
        Covered = covered;
    }

    internal byte[] Page { get; }
    internal int PageLength { get; }
    internal int Count { get; }

    /// <summary>The number of present values, from the start of the chunk, written as dictionary indices; the rest are PLAIN.</summary>
    internal int Covered { get; }

    internal void Indices(ColumnBuffer chunk, int start, int count, int[] destination, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        Array.Copy(_map, start, destination, 0, count);
    }

    /// <summary>Builds the chunk's dictionary when its estimated size beats PLAIN and <paramref name="alternative"/>.</summary>
    internal static ChunkDictionary? Build(ColumnBuffer chunk, int pageLimit, long alternative, DictionaryScratch scratch, CancellationToken token) {
        if (chunk.Count < 2) return null;
        switch (chunk.Physical) {
            case 1: return Build(chunk, chunk.Int32s!, scratch.Int32s, scratch, pageLimit, alternative, token);
            case 2: return Build(chunk, chunk.Int64s!, scratch.Int64s, scratch, pageLimit, alternative, token);
            case 4:
                // Floating-point entries are distinct by bit pattern, so -0 and each NaN payload keep their own entry.
                int[] singles = scratch.SingleKeys(chunk.Count);
                for (int i = 0; i < chunk.Count; i++) singles[i] = SingleBits(chunk.Singles![i]);
                return Build(chunk, singles, scratch.Int32s, scratch, pageLimit, alternative, token);
            case 5:
                long[] doubles = scratch.DoubleKeys(chunk.Count);
                for (int i = 0; i < chunk.Count; i++) doubles[i] = BitConverter.DoubleToInt64Bits(chunk.Doubles![i]);
                return Build(chunk, doubles, scratch.Int64s, scratch, pageLimit, alternative, token);
            case 6:
            case 7: return Build(chunk, chunk.Bytes!, scratch.Bytes, scratch, pageLimit, alternative, token);
            default: return null;
        }
    }

    private static ChunkDictionary? Build<TKey>(ColumnBuffer chunk, TKey[] keys, Dictionary<TKey, int> indices, DictionaryScratch scratch,
        int pageLimit, long alternative, CancellationToken token) where TKey : notnull {
        try {
            return Build(chunk, keys, indices, scratch.Map(chunk.Count), scratch.Entries, pageLimit, alternative, token);
        } finally {
            // Release the chunk's byte arrays and keep the table's capacity for the next chunk.
            indices.Clear();
        }
    }

    private static ChunkDictionary? Build<TKey>(ColumnBuffer chunk, TKey[] keys, Dictionary<TKey, int> indices, int[] map, MemoryStream entries,
        int pageLimit, long alternative, CancellationToken token) where TKey : notnull {
        entries.SetLength(0);
        long plainTotal = chunk.Physical is 6 or 7 ? 0 : (long)chunk.Count * Encodings.FixedWidth(chunk.Leaf.Field);
        if (chunk.Physical is 6 or 7)
            for (int i = 0; i < chunk.Count; i++) plainTotal += chunk.Bytes![i].Length + (chunk.Physical == 6 ? 4L : 0L);
        long smallest = Math.Min(plainTotal, alternative);
        // Indices are written as an RLE/bit-packed hybrid: a value in a run shorter than eight is bit-packed at the
        // index width, and every longer run takes at least one byte.
        long packedValues = 0, longRuns = 0;
        int last = -1, run = 0;
        for (int i = 0; i < chunk.Count; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            if (!indices.TryGetValue(keys[i], out int index)) {
                index = indices.Count;
                // Past the first 65,536 entries, a chunk where nearly every value is new won't shrink enough to pay
                // for hashing the rest of it.
                if (index >= 65536 && (long)index * 8 > (i + 1L) * 7) return null;
                indices.Add(keys[i], index);
                long before = entries.Length;
                PlainValues.WriteOne(entries, chunk, i);
                if (entries.Length > pageLimit) {
                    entries.SetLength(before);
                    return Prefix(chunk, map, entries, index, i, alternative);
                }
                // Entries, finished runs and index width only grow, so once this lower bound reaches the smallest
                // alternative the final size cannot win either.
                long lowest = entries.Length + (packedValues * Encodings.Width(indices.Count - 1) + 7) / 8 + longRuns + 32;
                if (lowest >= smallest) return null;
            }
            map[i] = index;
            if (last == index) run++;
            else {
                if (run >= 8) longRuns++;
                else packedValues += run;
                last = index;
                run = 1;
            }
        }
        int width = Encodings.Width(indices.Count - 1);
        long estimated = entries.Length + Encodings.HybridLength(map, chunk.Count, width) + 32;
        return estimated < smallest ? new ChunkDictionary(indices.Count, entries.GetBuffer(), (int)entries.Length, map, chunk.Count) : null;
    }

    // The dictionary filled its page before the chunk ended. The values before that point keep it when it makes them
    // smaller than PLAIN, and the rest of the chunk is written PLAIN. A delta-encoded alternative covers the whole
    // chunk, so it is never split.
    private static ChunkDictionary? Prefix(ColumnBuffer chunk, int[] map, MemoryStream entries, int count, int covered, long alternative) {
        if (count == 0 || alternative != long.MaxValue) return null;
        long plain = 0;
        if (chunk.Physical is 6 or 7)
            for (int i = 0; i < covered; i++) plain += chunk.Bytes![i].Length + (chunk.Physical == 6 ? 4L : 0L);
        else plain = (long)covered * Encodings.FixedWidth(chunk.Leaf.Field);
        long estimated = entries.Length + Encodings.HybridLength(map, covered, Encodings.Width(count - 1)) + 32;
        return estimated < plain ? new ChunkDictionary(count, entries.GetBuffer(), (int)entries.Length, map, covered) : null;
    }

    internal static int SingleBits(float value) => new SingleBitsView { Single = value }.Bits;

    [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Explicit)]
    private struct SingleBitsView {
        [System.Runtime.InteropServices.FieldOffset(0)] internal float Single;
        [System.Runtime.InteropServices.FieldOffset(0)] internal int Bits;
    }

    internal sealed class ByteSequenceComparer : IEqualityComparer<byte[]> {
        internal static readonly ByteSequenceComparer Instance = new();

        public bool Equals(byte[]? left, byte[]? right) {
            if (ReferenceEquals(left, right)) return true;
            if (left == null || right == null || left.Length != right.Length) return false;
            for (int i = 0; i < left.Length; i++) if (left[i] != right[i]) return false;
            return true;
        }

        public int GetHashCode(byte[] value) {
            int hash = 17;
            foreach (byte item in value) hash = unchecked(hash * 31 + item);
            return hash;
        }
    }
}

/// <summary>Hash tables and buffers that dictionary building reuses from one column chunk to the next.</summary>
internal sealed class DictionaryScratch {
    private int[] _map = Array.Empty<int>();
    private int[] _singles = Array.Empty<int>();
    private long[] _doubles = Array.Empty<long>();
    internal readonly Dictionary<int, int> Int32s = new();
    internal readonly Dictionary<long, int> Int64s = new();
    internal readonly Dictionary<byte[], int> Bytes = new(ChunkDictionary.ByteSequenceComparer.Instance);
    internal readonly MemoryStream Entries = new();

    internal int[] Map(int count) => _map.Length >= count ? _map : _map = new int[count];
    internal int[] SingleKeys(int count) => _singles.Length >= count ? _singles : _singles = new int[count];
    internal long[] DoubleKeys(int count) => _doubles.Length >= count ? _doubles : _doubles = new long[count];
}
