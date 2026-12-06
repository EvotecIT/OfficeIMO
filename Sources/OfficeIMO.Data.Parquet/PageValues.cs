namespace OfficeIMO.Data.Parquet;

internal static partial class Encodings {
    internal static object[] ReadValues(Stream input, ParquetField field, int encoding, int count,
        object[]? dictionary, DecodeBudget budget, DecodeBudget total, CancellationToken token) {
        var values = new object[count];
        switch (encoding) {
            case 0:
                if (field.Physical == 0) {
                    for (int i = 0; i < count;) {
                        int packed = Wire.Byte(input);
                        for (int bit = 0; bit < 8 && i < count; bit++) values[i++] = (packed & (1 << bit)) != 0;
                    }
                } else {
                    for (int i = 0; i < count; i++) {
                        if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                        values[i] = ReadPlain(input, field);
                    }
                }
                break;
            case 2:
            case 8:
                if (count == 0 && input.Position == input.Length) break;
                if (dictionary is null) throw Wire.Invalid("Dictionary data page without a dictionary.");
                var indices = Hybrid(input, Wire.Byte(input), count, dictionary.Length - 1);
                for (int i = 0; i < count; i++) values[i] = dictionary[indices[i]];
                break;
            case 3 when field.Physical == 0:
                var booleans = ReadSizedHybrid(input, 1, count, 1);
                for (int i = 0; i < count; i++) values[i] = booleans[i] != 0;
                break;
            case 5 when field.Physical is 1 or 2:
                var numbers = Delta(input, count, field.Physical == 1 ? 32 : 64, token);
                for (int i = 0; i < count; i++) values[i] = field.Physical == 1 ? (object)(int)numbers[i] : numbers[i];
                break;
            case 6 when field.Physical == 6:
            case 7 when field.Physical is 6 or 7:
                ReadDeltaBytes(input, field, encoding == 7, values, budget, total, token);
                break;
            case 9 when field.Physical is 1 or 2 or 4 or 5 or 7:
                int width = FixedWidth(field);
                int length = checked(width * count);
                byte[] lanes = Wire.Bytes(input, length, token);
                byte[] value = new byte[length == 0 ? 0 : width];
                using (var buffer = Wire.View(value, 0, value.Length)) {
                    for (int i = 0; i < count; i++) {
                        if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                        for (int lane = 0; lane < width; lane++) value[lane] = lanes[lane * count + i];
                        buffer.Position = 0;
                        values[i] = ReadPlain(buffer, field);
                    }
                }
                break;
            default: throw new NotSupportedException($"Parquet encoding {encoding} is unsupported for physical type {field.Physical}.");
        }
        if (input.Position != input.Length) throw Wire.Invalid("Trailing bytes in a value stream.");
        return values;
    }

    private static long[] Delta(Stream input, int count, int maxWidth, CancellationToken token) {
        if (count == 0 && input.Position == input.Length) return Array.Empty<long>();
        int block = Wire.Count(Wire.VarUInt(input), 1 << 20);
        int miniCount = Wire.Count(Wire.VarUInt(input), block);
        ulong declared = Wire.VarUInt(input);
        if (block == 0 || block % 128 != 0 || miniCount == 0 || block % miniCount != 0
            || block / miniCount % 32 != 0 || declared != (ulong)count) throw Wire.Invalid("Invalid delta encoding header.");
        int miniSize = block / miniCount;
        long first = Wire.ZigZag(input);
        var values = new long[count];
        if (count == 0) return values;
        values[0] = maxWidth == 32 ? unchecked((int)first) : first;
        int offset = 1;
        while (offset < count) {
            token.ThrowIfCancellationRequested();
            long minimum = Wire.ZigZag(input);
            var widths = Wire.Bytes(input, miniCount);
            for (int i = 0; i < miniCount && offset < count; i++) {
                int width = widths[i];
                if (width > maxWidth) throw Wire.Invalid("Delta miniblock width exceeds its physical type.");
                var packed = Wire.Bytes(input, miniSize / 8 * width);
                long bit = 0;
                int end = offset + Math.Min(miniSize, count - offset);
                for (; offset < end; offset++) {
                    long next = unchecked(values[offset - 1] + minimum + (long)Unpack(packed, ref bit, width));
                    values[offset] = maxWidth == 32 ? unchecked((int)next) : next;
                }
            }
        }
        return values;
    }

    private static void ReadDeltaBytes(Stream input, ParquetField field, bool prefixEncoded, object[] values,
        DecodeBudget budget, DecodeBudget total, CancellationToken token) {
        var prefixes = prefixEncoded ? Delta(input, values.Length, 32, token) : null;
        var lengths = Delta(input, values.Length, 32, token);
        byte[] previous = Array.Empty<byte>();
        for (int i = 0; i < values.Length; i++) {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            int prefix = Wire.Count((ulong)(prefixes?[i] ?? 0), previous.Length);
            int suffix = Wire.Count((ulong)lengths[i], int.MaxValue - prefix);
            int length = prefix + suffix;
            if (field.Physical == 7 && length != field.Length) throw Wire.Invalid("Unexpected fixed-size delta value length.");
            if (prefix > 0) {
                budget.Charge(prefix);
                total.Charge(prefix);
            }
            var tail = Wire.Bytes(input, suffix, token);
            if (prefix == 0) {
                previous = tail;
            } else {
                var current = new byte[length];
                Buffer.BlockCopy(previous, 0, current, 0, prefix);
                Buffer.BlockCopy(tail, 0, current, prefix, suffix);
                previous = current;
            }
            values[i] = previous;
        }
    }
}

internal sealed class DecodeBudget {
    private long _remaining;
    private readonly DecodeBudget? _cumulative;
    internal DecodeBudget(long bytes, DecodeBudget? cumulative = null) {
        _remaining = bytes;
        _cumulative = cumulative;
    }
    internal DecodeBudget Copy() => new(_remaining);
    internal long Remaining => _remaining;
    internal void Reset(long bytes) => _remaining = bytes;
    internal void Charge(long bytes) {
        if (bytes < 0 || bytes > _remaining) throw Wire.Invalid("The decompressed byte limit is exceeded.");
        _cumulative?.Charge(bytes);
        _remaining -= bytes;
    }
}
