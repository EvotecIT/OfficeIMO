namespace OfficeIMO.Data.Parquet;

internal enum CompactType { True = 1, False, Byte, I16, I32, I64, Double, Binary, List, Set, Map, Struct, Uuid }

internal sealed class Compact {
    private readonly SortedDictionary<int, (CompactType Type, object Value)> _fields = new();

    internal bool Has(int id) => _fields.ContainsKey(id);
    internal int FirstId => _fields.Count == 1 ? _fields.Keys.First() : throw Wire.Invalid("Expected a single union member.");
    internal long Integer(int id, long? fallback = null) => Value<long>(id, fallback);
    internal int Int(int id, int? fallback = null) {
        long value = Integer(id, fallback);
        return value >= int.MinValue && value <= int.MaxValue ? (int)value : throw Wire.Invalid("An integer exceeds 32 bits.");
    }
    internal bool Boolean(int id, bool? fallback = null) => Value<bool>(id, fallback);
    internal Compact Structure(int id) => Required<Compact>(id);
    internal byte[] Binary(int id) => Required<byte[]>(id);
    internal string String(int id) => Wire.Utf8.GetString(Binary(id));
    internal T[] List<T>(int id) {
        var list = Required<object[]>(id);
        var values = new T[list.Length];
        for (int i = 0; i < values.Length; i++)
            values[i] = list[i] is T element ? element : throw Wire.Invalid("Unexpected list element type.");
        return values;
    }

    private T Value<T>(int id, T? fallback) where T : struct =>
        Has(id) || !fallback.HasValue ? Required<T>(id) : fallback.Value;

    private T Required<T>(int id) =>
        _fields.TryGetValue(id, out var field) && field.Value is T value
            ? value : throw Wire.Invalid($"Missing or invalid metadata field {id}.");

    internal Compact Add(int id, CompactType kind, object value) {
        if (_fields.ContainsKey(id)) throw Wire.Invalid("Duplicate metadata field.");
        _fields.Add(id, (kind, value));
        return this;
    }

    internal Compact Put(int id, int value) => Add(id, CompactType.I32, (long)value);
    internal Compact Put(int id, long value) => Add(id, CompactType.I64, value);
    internal Compact Put(int id, bool value) => Add(id, value ? CompactType.True : CompactType.False, value);
    internal Compact Put(int id, Compact value) => Add(id, CompactType.Struct, value);
    internal Compact Put(int id, string value) => Put(id, Wire.Utf8.GetBytes(value));
    internal Compact Put(int id, byte[] value) => Add(id, CompactType.Binary, value);
    internal Compact PutList(int id, CompactType type, params object[] values) => Add(id, CompactType.List, (type, values));

    // itemLimitName names the option that sets itemLimit, or is null for a bound the format fixes.
    internal static Compact Read(Stream stream, int byteLimit, int itemLimit, string? itemLimitName = null) =>
        new Decoder(stream, byteLimit, itemLimit, itemLimitName).Structure(0);

    private sealed class Decoder {
        private readonly Stream _stream;
        private readonly int _byteLimit;
        private readonly int _itemLimit;
        private readonly string? _itemLimitName;
        private int _remaining;

        internal Decoder(Stream stream, int byteLimit, int itemLimit, string? itemLimitName) {
            _stream = stream;
            _byteLimit = byteLimit;
            _itemLimit = itemLimit;
            _itemLimitName = itemLimitName;
            _remaining = itemLimit;
        }

        private void Reserve(int count) {
            if (count > _remaining) {
                const string message = "Invalid Parquet data. Compact Protocol item limit exceeded.";
                if (_itemLimitName != null) throw new OfficeLimitExceededException(OfficeLimitOwners.Parquet, _itemLimitName, _itemLimit, message: message);
                throw Wire.Invalid("Compact Protocol item limit exceeded.");
            }
            _remaining -= count;
        }

        internal Compact Structure(int depth) {
            if (depth >= 64) throw Wire.Invalid("Compact Protocol nesting limit exceeded.");
            var result = new Compact();
            int id = 0;
            while (true) {
                int header = Wire.Byte(_stream);
                if (header == 0) return result;
                Reserve(1);
                int delta = header >> 4;
                long field = delta == 0 ? Wire.ZigZag(_stream) : id + delta;
                if (field < short.MinValue || field > short.MaxValue) throw Wire.Invalid("Invalid Compact Protocol field ID.");
                id = (int)field;
                var kind = (CompactType)(header & 15);
                result.Add(id, kind, ReadValue(kind, depth + 1, false));
            }
        }

        private object ReadValue(CompactType kind, int depth, bool collection) {
            if (depth >= 64) throw Wire.Invalid("Compact Protocol nesting limit exceeded.");
            switch (kind) {
                case CompactType.True:
                case CompactType.False:
                    int boolean = collection ? Wire.Byte(_stream) : (int)kind;
                    return boolean == 1 ? true : boolean == 2 ? false : throw Wire.Invalid("Invalid Compact Protocol Boolean.");
                case CompactType.Byte: return (long)(sbyte)Wire.Byte(_stream);
                case CompactType.I16:
                case CompactType.I32:
                case CompactType.I64: return Wire.ZigZag(_stream);
                case CompactType.Double: return Wire.ReadUInt(_stream, 8);
                case CompactType.Binary: return Wire.Bytes(_stream, Wire.Count(Wire.VarUInt(_stream), _byteLimit));
                case CompactType.Uuid: return Wire.Bytes(_stream, 16);
                case CompactType.Struct: return Structure(depth);
                case CompactType.List:
                case CompactType.Set:
                    int header = Wire.Byte(_stream);
                    int count = header >> 4;
                    if (count == 15) count = Wire.Count(Wire.VarUInt(_stream), _remaining);
                    Reserve(count);
                    var items = new object[count];
                    for (int i = 0; i < count; i++) items[i] = ReadValue((CompactType)(header & 15), depth + 1, true);
                    return items;
                case CompactType.Map:
                    int pairs = Wire.Count(Wire.VarUInt(_stream), _remaining / 2);
                    Reserve(pairs * 2);
                    if (pairs > 0) {
                        int types = Wire.Byte(_stream);
                        for (int i = 0; i < pairs; i++) {
                            ReadValue((CompactType)(types >> 4), depth + 1, true);
                            ReadValue((CompactType)(types & 15), depth + 1, true);
                        }
                    }
                    return Array.Empty<object>();
                default: throw Wire.Invalid("Unknown Compact Protocol type.");
            }
        }
    }

    internal void Write(Stream stream, int limit, CancellationToken token) => WriteStructure(stream, ref limit, token);

    private void WriteStructure(Stream stream, ref int remaining, CancellationToken token) {
        Reserve(ref remaining, _fields.Count);
        int previous = 0;
        foreach (var field in _fields) {
            token.ThrowIfCancellationRequested();
            int delta = field.Key - previous;
            int prefix = delta > 0 && delta <= 15 ? delta : 0;
            stream.WriteByte((byte)((prefix << 4) | (int)field.Value.Type));
            if (prefix == 0) Wire.ZigZag(stream, field.Key);
            WriteValue(stream, field.Value.Type, field.Value.Value, ref remaining, token);
            previous = field.Key;
        }
        stream.WriteByte(0);
    }

    private static void Reserve(ref int remaining, int count) {
        if (count > remaining) throw new OfficeLimitExceededException(OfficeLimitOwners.Parquet, "MaxMetadataItems", null, message: "The Parquet metadata item limit is exceeded.");
        remaining -= count;
    }

    private static void WriteValue(Stream stream, CompactType type, object value, ref int remaining, CancellationToken token) {
        switch (type) {
            case CompactType.True:
            case CompactType.False: break;
            case CompactType.Byte: stream.WriteByte((byte)(long)value); break;
            case CompactType.I16:
            case CompactType.I32:
            case CompactType.I64: Wire.ZigZag(stream, (long)value); break;
            case CompactType.Binary:
                var bytes = (byte[])value;
                Wire.VarUInt(stream, (ulong)bytes.Length);
                stream.Write(bytes, 0, bytes.Length);
                break;
            case CompactType.Struct: ((Compact)value).WriteStructure(stream, ref remaining, token); break;
            case CompactType.List:
                var list = ((CompactType Type, object[] Values))value;
                int count = list.Values.Length;
                Reserve(ref remaining, count);
                stream.WriteByte((byte)((Math.Min(count, 15) << 4) | (int)list.Type));
                if (count >= 15) Wire.VarUInt(stream, (ulong)count);
                foreach (object item in list.Values) WriteValue(stream, list.Type, item, ref remaining, token);
                break;
            default: throw new InvalidOperationException("Unsupported metadata write type.");
        }
    }
}
