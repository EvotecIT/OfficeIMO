using System.Text;

namespace OfficeIMO.IWork.Internal;

internal enum IWorkWireKind {
    Varint,
    Fixed64,
    Bytes,
    Fixed32
}

internal sealed class IWorkWireValue {
    internal IWorkWireValue(ulong value, IWorkWireKind kind) {
        Unsigned = value;
        Kind = kind;
    }

    internal IWorkWireValue(byte[] bytes) {
        Bytes = bytes;
        Kind = IWorkWireKind.Bytes;
    }

    internal IWorkWireKind Kind { get; }
    internal ulong Unsigned { get; }
    internal byte[]? Bytes { get; }
}

internal sealed class IWorkWireMessage {
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);
    private readonly Dictionary<int, List<IWorkWireValue>> _fields;
    private readonly IWorkLoadOptions _options;
    private readonly int _depth;
    private readonly int _totalFieldCount;
    private readonly Dictionary<int, (IWorkWireMessage? Message, InvalidDataException? Error)> _nestedMessages = new();
    private readonly object _nestedMessageLock = new();

    internal IWorkWireMessage(Dictionary<int, List<IWorkWireValue>> fields, IWorkLoadOptions options, int depth,
        int totalFieldCount) {
        _fields = fields;
        _options = options;
        _depth = depth;
        _totalFieldCount = totalFieldCount;
    }

    internal ulong? GetUnsigned(int field) {
        IWorkWireValue? value = Values(field).LastOrDefault(candidate => candidate.Kind == IWorkWireKind.Varint);
        return value?.Unsigned;
    }

    internal IReadOnlyList<ulong> GetRepeatedUnsigned(int field, bool packed = false) =>
        GetRepeatedUnsigned(field, packed, _options.MaxProtobufFieldCount, nameof(IWorkLoadOptions.MaxProtobufFieldCount));

    /// <param name="field">The field number.</param>
    /// <param name="packed">Whether packed values are accepted.</param>
    /// <param name="maximumValues">The remaining aggregate allowance.</param>
    /// <param name="limitName">The <see cref="IWorkLoadOptions"/> property that sets <paramref name="maximumValues"/>.</param>
    internal IReadOnlyList<ulong> GetRepeatedUnsigned(int field, bool packed,
        int maximumValues, string limitName) {
        ArgumentOutOfRangeException.ThrowIfNegative(maximumValues);
        int effectiveMaximum = Math.Min(maximumValues, _options.MaxProtobufFieldCount);
        string limitDescription = effectiveMaximum < maximumValues
            ? $"configured value limit of {_options.MaxProtobufFieldCount}"
            : $"remaining aggregate limit of {maximumValues}";
        string effectiveLimitName = effectiveMaximum < maximumValues
            ? nameof(IWorkLoadOptions.MaxProtobufFieldCount)
            : limitName;
        var result = new List<ulong>();
        foreach (IWorkWireValue value in Values(field)) {
            if (value.Kind == IWorkWireKind.Varint) {
                if (result.Count >= effectiveMaximum) {
                    throw IWorkProtobuf.LimitException(effectiveLimitName, effectiveMaximum, $"A repeated protobuf value exceeds the {limitDescription}.");
                }
                result.Add(value.Unsigned);
            } else if (packed && value.Kind == IWorkWireKind.Bytes && value.Bytes != null) {
                int offset = 0;
                while (offset < value.Bytes.Length) {
                    if (result.Count >= effectiveMaximum) {
                        throw IWorkProtobuf.LimitException(effectiveLimitName, effectiveMaximum, $"A repeated protobuf value exceeds the {limitDescription}.");
                    }
                    result.Add(IWorkProtobuf.ReadVarint(value.Bytes, ref offset));
                }
            }
        }
        return result;
    }

    internal uint? GetFixed32(int field) {
        IWorkWireValue? value = Values(field).LastOrDefault(candidate => candidate.Kind == IWorkWireKind.Fixed32);
        return value == null ? null : (uint)value.Unsigned;
    }

    internal float? GetFloat(int field) {
        uint? value = GetFixed32(field);
        return value.HasValue ? BitConverter.ToSingle(BitConverter.GetBytes(value.Value), 0) : null;
    }

    internal IReadOnlyList<float> GetRepeatedFloat(int field) => Values(field)
        .Where(candidate => candidate.Kind == IWorkWireKind.Fixed32)
        .Select(candidate => BitConverter.ToSingle(BitConverter.GetBytes((uint)candidate.Unsigned), 0))
        .ToArray();

    internal ulong? GetFixed64(int field) {
        IWorkWireValue? value = Values(field).LastOrDefault(candidate => candidate.Kind == IWorkWireKind.Fixed64);
        return value?.Unsigned;
    }

    internal double? GetDouble(int field) {
        ulong? value = GetFixed64(field);
        return value.HasValue ? BitConverter.Int64BitsToDouble(unchecked((long)value.Value)) : null;
    }

    internal byte[]? GetBytes(int field) =>
        Values(field).LastOrDefault(candidate => candidate.Kind == IWorkWireKind.Bytes)?.Bytes;

    internal bool HasBytes(int field) =>
        Values(field).Any(candidate => candidate.Kind == IWorkWireKind.Bytes);

    internal bool HasField(int field) => Values(field).Count > 0;

    internal int FieldCount(int field) => Values(field).Count;
    internal int TotalFieldCount => _totalFieldCount;

    internal IEnumerable<IWorkWireValue> EnumerateValues(int field) => Values(field);

    internal bool HasUnexpectedWireKind(int field, IWorkWireKind expectedKind) {
        if (!_fields.TryGetValue(field, out List<IWorkWireValue>? values)) return false;
        for (int index = 0; index < values.Count; index++) {
            if (values[index].Kind != expectedKind) return true;
        }
        return false;
    }

    internal bool HasUnexpectedWireKind(int field, params IWorkWireKind[] expectedKinds) {
        if (!_fields.TryGetValue(field, out List<IWorkWireValue>? values)) return false;
        for (int index = 0; index < values.Count; index++) {
            bool expected = false;
            for (int kind = 0; kind < expectedKinds.Length; kind++) {
                if (values[index].Kind == expectedKinds[kind]) { expected = true; break; }
            }
            if (!expected) return true;
        }
        return false;
    }

    internal IReadOnlyList<byte[]> GetRepeatedBytes(int field) => Values(field)
        .Where(candidate => candidate.Kind == IWorkWireKind.Bytes && candidate.Bytes != null)
        .Select(candidate => candidate.Bytes!)
        .ToArray();

    internal IEnumerable<byte[]> EnumerateRepeatedBytes(int field) {
        foreach (IWorkWireValue value in Values(field)) {
            if (value.Kind == IWorkWireKind.Bytes && value.Bytes != null) yield return value.Bytes;
        }
    }

    internal IWorkWireMessage ParseNestedMessage(byte[] bytes) =>
        IWorkProtobuf.Parse(bytes, _options, _depth + 1);

    internal int CountNestedFields(byte[] bytes, int field) =>
        IWorkProtobuf.CountFields(bytes, field, _options.MaxProtobufFieldCount);

    internal int CountNestedFields(byte[] bytes, int field,
        out int totalFieldCount) =>
        IWorkProtobuf.CountFields(bytes, field, _options.MaxProtobufFieldCount,
            out totalFieldCount);

    internal string? GetString(int field) => GetString(field, out _);

    internal string? GetString(int field, out bool complete) {
        complete = true;
        if (!HasField(field)) return null;
        if (FieldCount(field) != 1
            || HasUnexpectedWireKind(field, IWorkWireKind.Bytes)) {
            complete = false;
            return null;
        }
        byte[]? bytes = GetBytes(field);
        if (bytes == null) {
            complete = false;
            return null;
        }
        try {
            string value = StrictUtf8.GetString(bytes);
            complete = IWorkXmlText.IsRepresentable(value);
            return complete ? value : null;
        } catch (DecoderFallbackException) {
            complete = false;
            return null;
        }
    }

    internal IWorkWireMessage? GetMessage(int field) {
        byte[]? bytes = GetBytes(field);
        if (bytes == null) return null;
        lock (_nestedMessageLock) {
            if (_nestedMessages.TryGetValue(field, out var cached)) {
                if (cached.Error != null) throw cached.Error;
                return cached.Message;
            }
            try {
                IWorkWireMessage message = IWorkProtobuf.Parse(bytes, _options, _depth + 1);
                _nestedMessages.Add(field, (message, null));
                return message;
            } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
                _nestedMessages.Add(field, (null, exception));
                throw;
            }
        }
    }

    internal IReadOnlyList<IWorkWireMessage> GetRepeatedMessages(int field) {
        var result = new List<IWorkWireMessage>();
        foreach (byte[] bytes in GetRepeatedBytes(field)) {
            result.Add(IWorkProtobuf.Parse(bytes, _options, _depth + 1));
        }
        return result;
    }

    private IReadOnlyList<IWorkWireValue> Values(int field) =>
        _fields.TryGetValue(field, out List<IWorkWireValue>? values)
            ? values
            : Array.Empty<IWorkWireValue>();
}

internal static class IWorkProtobuf {
    private const ulong MaximumFieldNumber = (1UL << 29) - 1;

    /// <summary>Distinguishes configured limits from malformed source bytes during recovery.</summary>
    internal static bool IsLimitException(Exception exception) =>
        exception is OfficeLimitExceededException;

    /// <summary>Reports a configured limit so nested readers cannot downgrade it to partial content.</summary>
    /// <param name="limitName">The <see cref="IWorkLoadOptions"/> property that sets the limit.</param>
    /// <param name="limit">The configured value.</param>
    /// <param name="message">The message.</param>
    internal static OfficeLimitExceededException LimitException(string limitName, long limit, string message) =>
        new(OfficeLimitOwners.IWork, limitName, limit, message: message);

    internal static int CountFields(byte[] data, int targetField, int maximumFields) {
        return CountFields(data, targetField, maximumFields, out _);
    }

    internal static int CountFields(byte[] data, int targetField, int maximumFields,
        out int totalFieldCount) {
        int offset = 0;
        int fieldCount = 0;
        int matchCount = 0;
        while (offset < data.Length) {
            int keyOffset = offset;
            ulong key = ReadVarint(data, ref offset);
            if (key >> 3 == 0 || key >> 3 > MaximumFieldNumber) {
                throw new InvalidDataException($"Invalid protobuf field number at offset {keyOffset}.");
            }
            int field = (int)(key >> 3);
            int wire = (int)(key & 7);
            if (field == targetField) matchCount++;
            switch (wire) {
                case 0:
                    ReadVarint(data, ref offset);
                    break;
                case 1:
                    EnsureAvailable(data, offset, 8, "fixed64");
                    offset += 8;
                    break;
                case 2:
                    ulong rawLength = ReadVarint(data, ref offset);
                    if (rawLength > int.MaxValue) {
                        throw new InvalidDataException("A protobuf field exceeds the supported length.");
                    }
                    int length = (int)rawLength;
                    EnsureAvailable(data, offset, length, "length-delimited field");
                    offset += length;
                    break;
                case 5:
                    EnsureAvailable(data, offset, 4, "fixed32");
                    offset += 4;
                    break;
                default:
                    throw new InvalidDataException($"Unsupported protobuf wire type {wire} at offset {keyOffset}.");
            }
            fieldCount++;
            if (fieldCount > maximumFields) {
                throw LimitException(nameof(IWorkLoadOptions.MaxProtobufFieldCount), maximumFields, $"A protobuf message exceeds the configured field limit of {maximumFields}.");
            }
        }
        totalFieldCount = fieldCount;
        return matchCount;
    }

    internal static IReadOnlyList<IWorkWireMessage> ParseRepeatedMessages(
        byte[] data, int targetField, int maximumMatches, string matchLimitName, IWorkLoadOptions options,
        out bool malformedTarget) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(targetField);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumMatches);
        var result = new List<IWorkWireMessage>();
        malformedTarget = false;
        int offset = 0;
        int fieldCount = 0;
        int matchCount = 0;
        while (offset < data.Length) {
            int keyOffset = offset;
            ulong key = ReadVarint(data, ref offset);
            if (key >> 3 == 0 || key >> 3 > MaximumFieldNumber) {
                throw new InvalidDataException($"Invalid protobuf field number at offset {keyOffset}.");
            }
            int field = (int)(key >> 3);
            int wire = (int)(key & 7);
            bool target = field == targetField;
            switch (wire) {
                case 0:
                    ReadVarint(data, ref offset);
                    if (target) malformedTarget = true;
                    break;
                case 1:
                    EnsureAvailable(data, offset, 8, "fixed64");
                    offset += 8;
                    if (target) malformedTarget = true;
                    break;
                case 2:
                    ulong rawLength = ReadVarint(data, ref offset);
                    if (rawLength > int.MaxValue) {
                        throw new InvalidDataException("A protobuf field exceeds the supported length.");
                    }
                    int length = (int)rawLength;
                    EnsureAvailable(data, offset, length, "length-delimited field");
                    if (target) {
                        if (matchCount >= maximumMatches) {
                            throw LimitException(matchLimitName, maximumMatches, $"A protobuf field exceeds the configured match limit of {maximumMatches}.");
                        }
                        matchCount++;
                        var bytes = new byte[length];
                        Buffer.BlockCopy(data, offset, bytes, 0, length);
                        try {
                            result.Add(Parse(bytes, options, depth: 1));
                        } catch (InvalidDataException exception) when (!IsLimitException(exception)) {
                            malformedTarget = true;
                        }
                    }
                    offset += length;
                    break;
                case 5:
                    EnsureAvailable(data, offset, 4, "fixed32");
                    offset += 4;
                    if (target) malformedTarget = true;
                    break;
                default:
                    throw new InvalidDataException(
                        $"Unsupported protobuf wire type {wire} at offset {keyOffset}.");
            }
            fieldCount++;
            if (fieldCount > options.MaxProtobufFieldCount) {
                throw LimitException(nameof(IWorkLoadOptions.MaxProtobufFieldCount), options.MaxProtobufFieldCount, $"A protobuf message exceeds the configured field limit of {options.MaxProtobufFieldCount}.");
            }
        }
        return result;
    }

    internal static IWorkWireMessage Parse(byte[] data, IWorkLoadOptions options, int depth = 0) {
        if (depth > options.MaxProtobufDepth) {
            throw LimitException(nameof(IWorkLoadOptions.MaxProtobufDepth), options.MaxProtobufDepth, $"Protobuf nesting exceeds the configured depth of {options.MaxProtobufDepth}.");
        }

        var fields = new Dictionary<int, List<IWorkWireValue>>();
        int offset = 0;
        int fieldCount = 0;
        while (offset < data.Length) {
            int keyOffset = offset;
            ulong key = ReadVarint(data, ref offset);
            if (key >> 3 == 0 || key >> 3 > MaximumFieldNumber) {
                throw new InvalidDataException($"Invalid protobuf field number at offset {keyOffset}.");
            }

            int field = (int)(key >> 3);
            int wire = (int)(key & 7);
            IWorkWireValue value;
            switch (wire) {
                case 0:
                    value = new IWorkWireValue(ReadVarint(data, ref offset), IWorkWireKind.Varint);
                    break;
                case 1:
                    EnsureAvailable(data, offset, 8, "fixed64");
                    value = new IWorkWireValue(ReadUInt64(data, offset), IWorkWireKind.Fixed64);
                    offset += 8;
                    break;
                case 2:
                    ulong rawLength = ReadVarint(data, ref offset);
                    if (rawLength > int.MaxValue) throw new InvalidDataException("A protobuf field exceeds the supported length.");
                    int length = (int)rawLength;
                    EnsureAvailable(data, offset, length, "length-delimited field");
                    var bytes = new byte[length];
                    Buffer.BlockCopy(data, offset, bytes, 0, length);
                    value = new IWorkWireValue(bytes);
                    offset += length;
                    break;
                case 5:
                    EnsureAvailable(data, offset, 4, "fixed32");
                    value = new IWorkWireValue(ReadUInt32(data, offset), IWorkWireKind.Fixed32);
                    offset += 4;
                    break;
                default:
                    throw new InvalidDataException($"Unsupported protobuf wire type {wire} at offset {keyOffset}.");
            }

            fieldCount++;
            if (fieldCount > options.MaxProtobufFieldCount) {
                throw LimitException(nameof(IWorkLoadOptions.MaxProtobufFieldCount), options.MaxProtobufFieldCount, $"A protobuf message exceeds the configured field limit of {options.MaxProtobufFieldCount}.");
            }
            if (!fields.TryGetValue(field, out List<IWorkWireValue>? values)) {
                values = new List<IWorkWireValue>();
                fields.Add(field, values);
            }
            values.Add(value);
        }
        return new IWorkWireMessage(fields, options, depth, fieldCount);
    }

    internal static ulong ReadVarint(byte[] data, ref int offset) {
        ulong result = 0;
        int shift = 0;
        while (shift < 64) {
            if (offset >= data.Length) throw new InvalidDataException($"Truncated varint at offset {offset}.");
            byte value = data[offset++];
            if (shift == 63 && (value & 0xfe) != 0) throw new InvalidDataException($"Varint overflows UInt64 at offset {offset - 1}.");
            result |= (ulong)(value & 0x7f) << shift;
            if ((value & 0x80) == 0) return result;
            shift += 7;
        }
        throw new InvalidDataException($"Varint exceeds ten bytes at offset {offset}.");
    }

    internal static uint ReadUInt32(byte[] data, int offset) =>
        (uint)(data[offset]
            | data[offset + 1] << 8
            | data[offset + 2] << 16
            | data[offset + 3] << 24);

    internal static ulong ReadUInt64(byte[] data, int offset) {
        ulong value = 0;
        for (int index = 0; index < 8; index++) value |= (ulong)data[offset + index] << (index * 8);
        return value;
    }

    private static void EnsureAvailable(byte[] data, int offset, int length, string label) {
        if (length < 0 || offset < 0 || offset > data.Length - length) {
            throw new InvalidDataException($"Truncated protobuf {label} at offset {offset}.");
        }
    }
}
