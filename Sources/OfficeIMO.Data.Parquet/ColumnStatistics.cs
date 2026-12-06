using System.Numerics;

namespace OfficeIMO.Data.Parquet;

internal static class ColumnStatistics {
    internal static Compact Build(ParquetField field, object[] values, int nulls, CancellationToken token) {
        var result = new Compact().Put(3, (long)nulls);
        object? minimum = null, maximum = null;
        for (int i = 0; i < values.Length; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            object value = values[i];
            if (value is float single && float.IsNaN(single) || value is double number && double.IsNaN(number)) continue;
            if (minimum is null || Compare(field, value, minimum) < 0) minimum = value;
            if (maximum is null || Compare(field, value, maximum) > 0) maximum = value;
        }
        if (minimum != null && maximum != null) {
            if (minimum is float a && a == 0) minimum = -0.0f;
            if (minimum is double b && b == 0) minimum = -0.0;
            if (maximum is float c && c == 0) maximum = 0.0f;
            if (maximum is double d && d == 0) maximum = 0.0;
            // Keep individual footer fields bounded even when a value fills a page.
            if (minimum is not byte[] min || min.Length <= 4096) result.Put(6, Encode(field, minimum)).Put(8, true);
            if (maximum is not byte[] max || max.Length <= 4096) result.Put(5, Encode(field, maximum)).Put(7, true);
        }
        return result;
    }

    private static byte[] Encode(ParquetField field, object value) {
        using var buffer = new MemoryStream();
        Encodings.WritePlain(buffer, field, value, statistic: true);
        return buffer.ToArray();
    }

    private static int Compare(ParquetField field, object left, object right) {
        if (field.Type == ParquetType.UInt32) return unchecked((uint)(int)left).CompareTo(unchecked((uint)(int)right));
        if (field.Type == ParquetType.UInt64) return unchecked((ulong)(long)left).CompareTo(unchecked((ulong)(long)right));
        if (left is byte[] first && right is byte[] second) {
            if (Values.IsWideTimestamp(field)) return new BigInteger(first).CompareTo(new BigInteger(second));
            if (field.Type == ParquetType.Decimal)
                return new BigInteger(first.Reverse().ToArray()).CompareTo(new BigInteger(second.Reverse().ToArray()));
            for (int i = 0; i < Math.Min(first.Length, second.Length); i++)
                if (first[i] != second[i]) return first[i].CompareTo(second[i]);
            return first.Length.CompareTo(second.Length);
        }
        return ((IComparable)left).CompareTo(right);
    }
}

internal sealed class ColumnDictionary {
    private readonly Dictionary<object, int> _indices;

    private ColumnDictionary(Dictionary<object, int> indices, byte[] page) {
        _indices = indices;
        Page = page;
    }

    internal byte[] Page { get; }
    internal int Count => _indices.Count;

    internal static ColumnDictionary? Build(ParquetField field, object[] values, int pageLimit, CancellationToken token) {
        if (values.Length < 2) return null;
        var indices = new Dictionary<object, int>(new PhysicalComparer());
        using var entries = new MemoryStream();
        long plainBytes = 0;
        long runBytes = 0;
        long plainTotal = 0;
        for (int i = 0; i < values.Length; i++) plainTotal += PlainBytes(field, values[i]);
        int last = -1, run = 0;
        for (int i = 0; i < values.Length; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            object value = values[i];
            if (!indices.TryGetValue(value, out int index)) {
                index = indices.Count;
                if (index >= 65536) return null;
                indices.Add(value, index);
                Encodings.WritePlain(entries, field, value);
                if (entries.Length > pageLimit) return null;
                // Entries, finished runs and index width only grow, and the open run adds at least one more header,
                // so once this lower bound reaches the plain size the final estimate cannot win either.
                long lowest = entries.Length + (runBytes + 1) * (1 + (Encodings.Width(indices.Count - 1) + 7) / 8) + 32;
                if (lowest >= plainTotal) return null;
            }
            plainBytes += PlainBytes(field, value);
            if (last == index) run++;
            else {
                if (run > 0) runBytes += VarintLength((uint)run << 1);
                last = index;
                run = 1;
            }
        }
        runBytes += VarintLength((uint)run << 1);
        int width = Encodings.Width(indices.Count - 1);
        long estimated = entries.Length + runBytes * (1 + (width + 7) / 8) + 32;
        return estimated < plainBytes ? new ColumnDictionary(indices, entries.ToArray()) : null;
    }

    private static long PlainBytes(ParquetField field, object value) =>
        value is byte[] bytes ? bytes.Length + (field.Physical == 6 ? 4L : 0L) : Encodings.FixedWidth(field);

    private static int VarintLength(uint value) {
        int bytes = 1;
        while ((value >>= 7) != 0) bytes++;
        return bytes;
    }

    internal void WriteIndices(Stream output, List<Cell> cells, int offset, int count, CancellationToken token) {
        var indices = new int[count];
        int present = 0;
        for (int i = 0; i < count; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            if (cells[offset + i].Value is object value) indices[present++] = _indices[value];
        }
        int width = Encodings.Width(_indices.Count - 1);
        output.WriteByte((byte)width);
        Encodings.WriteHybrid(output, indices, present, width);
    }

    private sealed class PhysicalComparer : IEqualityComparer<object> {
        public new bool Equals(object? left, object? right) => left switch {
            byte[] bytes => right is byte[] other && bytes.SequenceEqual(other),
            float single => right is float other && SingleBits(single) == SingleBits(other),
            double number => right is double other && BitConverter.DoubleToInt64Bits(number) == BitConverter.DoubleToInt64Bits(other),
            _ => object.Equals(left, right)
        };

        public int GetHashCode(object value) {
            if (value is float single) return SingleBits(single);
            if (value is double number) return BitConverter.DoubleToInt64Bits(number).GetHashCode();
            if (value is not byte[] bytes) return value.GetHashCode();
            int hash = 17;
            foreach (byte item in bytes) hash = unchecked(hash * 31 + item);
            return hash;
        }

        private static int SingleBits(float value) => BitConverter.ToInt32(BitConverter.GetBytes(value), 0);
    }
}
