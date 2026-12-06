namespace OfficeIMO.Data.Parquet;

internal static partial class Encodings {
    internal static PhysicalValues ReadValues(Stream input, ParquetField field, int encoding, int count,
        PhysicalValues? dictionary, DecodeBudget budget, DecodeBudget total, CancellationToken token) {
        PhysicalValues values;
        switch (encoding) {
            case 0:
                values = ReadPlainValues(input, field, count, token);
                break;
            case 2:
            case 8:
                if (count == 0 && input.Position == input.Length) {
                    values = PhysicalValues.Create(field.Physical, 0);
                    break;
                }
                if (dictionary is null) throw Wire.Invalid("Dictionary data page without a dictionary.");
                values = new DictionaryValues(dictionary, HybridToEnd(input, Wire.Byte(input), count, dictionary.Count - 1));
                break;
            case 3 when field.Physical == 0:
                var levels = ReadSizedHybrid(input, 1, count, 1);
                var booleans = new bool[count];
                for (int i = 0; i < count; i++) booleans[i] = levels[i] != 0;
                values = new BooleanValues(booleans);
                break;
            case 5 when field.Physical is 1 or 2:
                values = field.Physical == 2 ? new Int64Values(Delta(input, count, 64, token)) : new Int32Values(DeltaInt32(input, count, token));
                break;
            case 6 when field.Physical == 6:
            case 7 when field.Physical is 6 or 7:
                var bytes = new byte[count][];
                ReadDeltaBytes(input, field, encoding == 7, bytes, budget, total, token);
                values = new BytesValues(bytes);
                break;
            case 9 when field.Physical is 1 or 2 or 4 or 5 or 7:
                int width = FixedWidth(field);
                int length = checked(width * count);
                byte[] lanes = Wire.Bytes(input, length, token);
                // Gather each value's bytes from its lanes, then decode the gathered run as PLAIN.
                byte[] gathered = new byte[length];
                for (int i = 0; i < count; i++) {
                    if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                    for (int lane = 0; lane < width; lane++) gathered[i * width + lane] = lanes[lane * count + i];
                }
                using (var buffer = Wire.View(gathered, 0, gathered.Length)) values = ReadPlainValues(buffer, field, count, token);
                break;
            default: throw new NotSupportedException($"Parquet encoding {encoding} is unsupported for physical type {field.Physical}.");
        }
        if (input.Position != input.Length) throw Wire.Invalid("Trailing bytes in a value stream.");
        return values;
    }

    private static PhysicalValues ReadPlainValues(Stream input, ParquetField field, int count, CancellationToken token) {
        switch (field.Physical) {
            case 0: {
                var items = new bool[count];
                for (int i = 0; i < count;) {
                    int packed = Wire.Byte(input);
                    for (int bit = 0; bit < 8 && i < count; bit++) items[i++] = (packed & (1 << bit)) != 0;
                }
                return new BooleanValues(items);
            }
            case 1 or 4: {
                var (raw, at) = Wire.Span(input, checked(count * 4), token);
                if (field.Physical == 4) {
                    var floats = new float[count];
                    if (BitConverter.IsLittleEndian) Buffer.BlockCopy(raw, at, floats, 0, count * 4);
                    else for (int i = 0; i < count; i++) floats[i] = ReadSingle(LittleEndian32(raw, at + i * 4));
                    return new SingleValues(floats);
                }
                var ints = new int[count];
                if (BitConverter.IsLittleEndian) Buffer.BlockCopy(raw, at, ints, 0, count * 4);
                else for (int i = 0; i < count; i++) ints[i] = unchecked((int)LittleEndian32(raw, at + i * 4));
                return new Int32Values(ints);
            }
            case 2 or 5: {
                var (raw, at) = Wire.Span(input, checked(count * 8), token);
                if (field.Physical == 5) {
                    var doubles = new double[count];
                    if (BitConverter.IsLittleEndian) Buffer.BlockCopy(raw, at, doubles, 0, count * 8);
                    else for (int i = 0; i < count; i++) doubles[i] = BitConverter.Int64BitsToDouble(LittleEndian64(raw, at + i * 8));
                    return new DoubleValues(doubles);
                }
                var longs = new long[count];
                if (BitConverter.IsLittleEndian) Buffer.BlockCopy(raw, at, longs, 0, count * 8);
                else for (int i = 0; i < count; i++) longs[i] = LittleEndian64(raw, at + i * 8);
                return new Int64Values(longs);
            }
            default: {
                var items = new byte[count][];
                for (int i = 0; i < count; i++) {
                    if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                    items[i] = (byte[])ReadPlain(input, field);
                }
                return new BytesValues(items);
            }
        }
    }

    private static uint LittleEndian32(byte[] data, int offset) =>
        (uint)data[offset] | ((uint)data[offset + 1] << 8) | ((uint)data[offset + 2] << 16) | ((uint)data[offset + 3] << 24);

    private static long LittleEndian64(byte[] data, int offset) =>
        unchecked((long)((ulong)LittleEndian32(data, offset) | ((ulong)LittleEndian32(data, offset + 4) << 32)));

    private static long[] Delta(Stream input, int count, int maxWidth, CancellationToken token) {
        if (count == 0 && input.Position == input.Length) return Array.Empty<long>();
        var values = new long[count];
        Delta(input, count, maxWidth, values, null, token);
        return values;
    }

    private static int[] DeltaInt32(Stream input, int count, CancellationToken token) {
        if (count == 0 && input.Position == input.Length) return Array.Empty<int>();
        var values = new int[count];
        Delta(input, count, 32, null, values, token);
        return values;
    }

    // Fills either the 64-bit or the 32-bit output. Values wrap at the physical width, as the writer's deltas do.
    private static void Delta(Stream input, int count, int maxWidth, long[]? wide, int[]? narrow, CancellationToken token) {
        int block = Wire.Count(Wire.VarUInt(input), 1 << 20);
        int miniCount = Wire.Count(Wire.VarUInt(input), block);
        ulong declared = Wire.VarUInt(input);
        if (block == 0 || block % 128 != 0 || miniCount == 0 || block % miniCount != 0
            || block / miniCount % 32 != 0 || declared != (ulong)count) throw Wire.Invalid("Invalid delta encoding header.");
        int miniSize = block / miniCount;
        long first = Wire.ZigZag(input);
        if (count == 0) return;
        long previous = maxWidth == 32 ? unchecked((int)first) : first;
        if (narrow != null) narrow[0] = (int)previous;
        else wide![0] = previous;
        if (count == 1) return;
        // A miniblock never holds more deltas than remain, so a large declared block costs no more than the values.
        var deltas = new ulong[Math.Min(miniSize, count - 1)];
        int offset = 1;
        while (offset < count) {
            token.ThrowIfCancellationRequested();
            long minimum = Wire.ZigZag(input);
            var (widths, widthsAt) = Wire.Span(input, miniCount, token);
            for (int i = 0; i < miniCount && offset < count; i++) {
                int width = widths[widthsAt + i];
                if (width > maxWidth) throw Wire.Invalid("Delta miniblock width exceeds its physical type.");
                var (packed, packedAt) = Wire.Span(input, miniSize / 8 * width, token);
                int take = Math.Min(miniSize, count - offset);
                UnpackRun(packed, (long)packedAt * 8, width, deltas, take);
                if (narrow != null) {
                    int current = (int)previous;
                    for (int k = 0; k < take; k++) narrow[offset + k] = current = unchecked(current + (int)minimum + (int)deltas[k]);
                    previous = current;
                } else {
                    for (int k = 0; k < take; k++) {
                        long next = unchecked(previous + minimum + (long)deltas[k]);
                        wide![offset + k] = previous = maxWidth == 32 ? unchecked((int)next) : next;
                    }
                }
                offset += take;
            }
        }
    }

    private static void ReadDeltaBytes(Stream input, ParquetField field, bool prefixEncoded, byte[][] values,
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
