using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed class PstPropertyContextReader {
    private readonly PstHeap _heap;
    private readonly EmailStoreReaderOptions _options;
    private readonly CancellationToken _cancellationToken;

    internal PstPropertyContextReader(PstHeap heap, EmailStoreReaderOptions options,
        CancellationToken cancellationToken) {
        _heap = heap;
        _options = options;
        _cancellationToken = cancellationToken;
    }

    internal List<MapiProperty> ReadProperties(IDictionary<ushort, uint>? sourceHnids = null,
        ISet<ushort>? includedPropertyIds = null,
        ISet<ushort>? deferredPropertyIds = null,
        long? maximumDecodedBytes = null, int? fallbackCodePage = null,
        string limitName = nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes)) {
        if (_heap.ClientSignature != 0xBC) {
            throw new InvalidDataException("The PST node is not a Property Context.");
        }
        byte[] header = _heap.GetAllocation(_heap.UserRoot);
        if (header.Length < 8 || header[0] != 0xB5 || header[1] != 2 || header[2] != 6) {
            throw new InvalidDataException("The PST Property Context BTH header is invalid.");
        }

        int indexLevels = header[3];
        uint rootHid = EmailBinary.ReadUInt32(header, 4);
        var properties = new List<MapiProperty>();
        long decodedBytes = 0;
        long maximum = Math.Min(_options.MaxDecodedPropertyBytes,
            maximumDecodedBytes ?? _options.MaxDecodedPropertyBytes);
        if (maximum == _options.MaxDecodedPropertyBytes) {
            limitName = nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes);
        }
        if (rootHid != 0) {
            int recordCount = _heap.CountBthLeafRecords(rootHid, 8, indexLevels);
            properties.Capacity = Math.Min(recordCount, includedPropertyIds?.Count ?? _options.MaxPropertiesPerItem);
            int scannedPropertyCount = 0;
            foreach (ArraySegment<byte> record in _heap.EnumerateBthLeafRecords(rootHid, 2, 6, indexLevels)) {
                _cancellationToken.ThrowIfCancellationRequested();
                scannedPropertyCount++;
                if (scannedPropertyCount > _options.MaxPropertiesPerItem) {
                    throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem),
                        scannedPropertyCount, _options.MaxPropertiesPerItem);
                }
                ushort id = EmailBinary.ReadUInt16(record.Array!, record.Offset);
                if (includedPropertyIds != null && !includedPropertyIds.Contains(id)) continue;
                var type = (MapiPropertyType)EmailBinary.ReadUInt16(record.Array!, record.Offset + 2);
                uint rawValue = EmailBinary.ReadUInt32(record.Array!, record.Offset + 4);
                if (deferredPropertyIds != null && deferredPropertyIds.Contains(id)) {
                    uint sourceHnid = rawValue;
                    byte[]? deferredRawData = null;
                    if (type == MapiPropertyType.Object && rawValue != 0 &&
                        (rawValue & 0x1F) == 0) {
                        // PtypObject stores an eight-byte (NID, size) descriptor in
                        // the heap. Resolving only that descriptor keeps the actual
                        // embedded object deferred while exposing its subnode NID.
                        deferredRawData = _heap.ResolveHnid(rawValue, 8);
                        if (deferredRawData.Length >= 8) {
                            sourceHnid = EmailBinary.ReadUInt32(deferredRawData, 0);
                        }
                    }
                    if (sourceHnids != null) sourceHnids[id] = sourceHnid;
                    properties.Add(new MapiProperty(id, type, null) { RawData = deferredRawData });
                    continue;
                }
                MapiProperty property = DecodeProperty(
                    id, type, rawValue, ref decodedBytes, maximum, limitName, sourceHnids);
                properties.Add(property);
            }
        }

        DecodeString8Values(properties, ResolveCodePage(properties, fallbackCodePage));
        return properties;
    }

    /// <summary>Re-decodes STRING8 values from their raw bytes with the code page that owns them.</summary>
    internal static void DecodeString8Values(IEnumerable<MapiProperty> properties, int codePage) {
        foreach (MapiProperty property in properties) {
            if (property.PropertyType == MapiPropertyType.String8 && property.RawData != null) {
                property.Value = DecodeString8(property.RawData, codePage);
            } else if (property.PropertyType == MapiPropertyType.MultipleString8 && property.RawData != null) {
                property.Value = DecodeVariableElements(property.RawData)
                    .Select(value => DecodeString8(value, codePage))
                    .ToArray();
            }
        }
    }

    private MapiProperty DecodeProperty(ushort id, MapiPropertyType type, uint rawValue,
        ref long decodedBytes, long maximumDecodedBytes, string limitName,
        IDictionary<ushort, uint>? sourceHnids) {
        object? value;
        byte[]? rawData = null;
        switch (type) {
            case MapiPropertyType.Null:
                value = null;
                break;
            case MapiPropertyType.Integer16:
                value = unchecked((short)(rawValue & 0xFFFF));
                break;
            case MapiPropertyType.Integer32:
            case MapiPropertyType.ErrorCode:
                value = unchecked((int)rawValue);
                break;
            case MapiPropertyType.Floating32:
                value = BitConverter.ToSingle(BitConverter.GetBytes(rawValue), 0);
                break;
            case MapiPropertyType.Boolean:
                value = (rawValue & 0xFF) != 0;
                break;
            default:
                rawData = _heap.ResolveHnid(rawValue, maximumDecodedBytes, limitName);
                decodedBytes = checked(decodedBytes + rawData.Length);
                if (decodedBytes > maximumDecodedBytes) {
                    throw EmailStoreLimit.Exceeded(limitName, decodedBytes, maximumDecodedBytes);
                }
                if (sourceHnids != null) {
                    uint sourceHnid = rawValue;
                    // A PC PtypObject value is an HNID whose allocation contains the
                    // referenced subnode NID followed by its declared size. Retain the
                    // historical direct-NID shape for compact third-party fixtures.
                    if (type == MapiPropertyType.Object && (rawValue & 0x1F) == 0 && rawData.Length >= 8) {
                        sourceHnid = EmailBinary.ReadUInt32(rawData, 0);
                    }
                    sourceHnids[id] = sourceHnid;
                }
                value = DecodeVariable(type, rawData);
                break;
        }
        return new MapiProperty(id, type, value) { RawData = rawData };
    }

    internal static object? DecodeVariable(MapiPropertyType type, byte[] bytes) {
        switch (type) {
            case MapiPropertyType.Floating64:
            case MapiPropertyType.FloatingTime:
                return bytes.Length >= 8 ? BitConverter.ToDouble(bytes, 0) : null;
            case MapiPropertyType.Currency:
                return bytes.Length >= 8 ? (object)(EmailBinary.ReadInt64(bytes, 0) / 10000m) : null;
            case MapiPropertyType.Integer64:
                return bytes.Length >= 8 ? (object)EmailBinary.ReadInt64(bytes, 0) : null;
            case MapiPropertyType.Time:
                if (bytes.Length < 8) return null;
                try {
                    return new DateTimeOffset(DateTime.FromFileTimeUtc(EmailBinary.ReadInt64(bytes, 0)));
                } catch (ArgumentOutOfRangeException) {
                    return null;
                }
            case MapiPropertyType.Guid:
                return bytes.Length >= 16 ? new Guid(bytes.Take(16).ToArray()) : (object?)null;
            case MapiPropertyType.Unicode:
                return Encoding.Unicode.GetString(bytes).TrimEnd('\0');
            case MapiPropertyType.String8:
                return DecodeString8(bytes, 1252);
            case MapiPropertyType.MultipleInteger16:
                return ReadInt16Array(bytes);
            case MapiPropertyType.MultipleInteger32:
                return ReadInt32Array(bytes);
            case MapiPropertyType.MultipleFloating32:
                return ReadSingleArray(bytes);
            case MapiPropertyType.MultipleFloating64:
            case MapiPropertyType.MultipleFloatingTime:
                return ReadDoubleArray(bytes);
            case MapiPropertyType.MultipleCurrency:
                return ReadCurrencyArray(bytes);
            case MapiPropertyType.MultipleInteger64:
                return ReadInt64Array(bytes);
            case MapiPropertyType.MultipleTime:
                return ReadTimeArray(bytes);
            case MapiPropertyType.MultipleGuid:
                return ReadGuidArray(bytes);
            case MapiPropertyType.MultipleUnicode:
                return DecodeVariableElements(bytes)
                    .Select(value => Encoding.Unicode.GetString(value).TrimEnd('\0'))
                    .ToArray();
            case MapiPropertyType.MultipleString8:
                return DecodeVariableElements(bytes)
                    .Select(value => DecodeString8(value, 1252))
                    .ToArray();
            case MapiPropertyType.MultipleBinary:
                return DecodeVariableElements(bytes);
            default:
                return bytes;
        }
    }

    private static short[] ReadInt16Array(byte[] bytes) {
        EnsurePackedElementSize(bytes, 2);
        var values = new short[bytes.Length / 2];
        for (int index = 0; index < values.Length; index++) values[index] = EmailBinary.ReadInt16(bytes, index * 2);
        return values;
    }

    private static int[] ReadInt32Array(byte[] bytes) {
        EnsurePackedElementSize(bytes, 4);
        var values = new int[bytes.Length / 4];
        for (int index = 0; index < values.Length; index++) values[index] = EmailBinary.ReadInt32(bytes, index * 4);
        return values;
    }

    private static long[] ReadInt64Array(byte[] bytes) {
        EnsurePackedElementSize(bytes, 8);
        var values = new long[bytes.Length / 8];
        for (int index = 0; index < values.Length; index++) values[index] = EmailBinary.ReadInt64(bytes, index * 8);
        return values;
    }

    private static decimal[] ReadCurrencyArray(byte[] bytes) {
        EnsurePackedElementSize(bytes, 8);
        var values = new decimal[bytes.Length / 8];
        for (int index = 0; index < values.Length; index++)
            values[index] = EmailBinary.ReadInt64(bytes, index * 8) / 10000m;
        return values;
    }

    private static float[] ReadSingleArray(byte[] bytes) {
        EnsurePackedElementSize(bytes, 4);
        var values = new float[bytes.Length / 4];
        for (int index = 0; index < values.Length; index++) values[index] = BitConverter.ToSingle(bytes, index * 4);
        return values;
    }

    private static double[] ReadDoubleArray(byte[] bytes) {
        EnsurePackedElementSize(bytes, 8);
        var values = new double[bytes.Length / 8];
        for (int index = 0; index < values.Length; index++) values[index] = BitConverter.ToDouble(bytes, index * 8);
        return values;
    }

    private static DateTimeOffset?[] ReadTimeArray(byte[] bytes) {
        EnsurePackedElementSize(bytes, 8);
        var values = new DateTimeOffset?[bytes.Length / 8];
        for (int index = 0; index < values.Length; index++) {
            try {
                values[index] = new DateTimeOffset(DateTime.FromFileTimeUtc(EmailBinary.ReadInt64(bytes, index * 8)));
            } catch (ArgumentOutOfRangeException) {
                values[index] = null;
            }
        }
        return values;
    }

    private static Guid[] ReadGuidArray(byte[] bytes) {
        EnsurePackedElementSize(bytes, 16);
        var values = new Guid[bytes.Length / 16];
        for (int index = 0; index < values.Length; index++) {
            var value = new byte[16];
            Buffer.BlockCopy(bytes, index * 16, value, 0, value.Length);
            values[index] = new Guid(value);
        }
        return values;
    }

    private static byte[][] DecodeVariableElements(byte[] bytes) {
        if (bytes.Length < 4) throw new InvalidDataException("A variable multi-valued PST property is truncated.");
        uint rawCount = EmailBinary.ReadUInt32(bytes, 0);
        if (rawCount > int.MaxValue) {
            throw new InvalidDataException("A variable multi-valued PST property declares too many elements.");
        }
        int count = (int)rawCount;
        int dataStart = checked(4 + count * 4);
        if (dataStart > bytes.Length) {
            throw new InvalidDataException("A variable multi-valued PST property offset table is truncated.");
        }
        var values = new byte[count][];
        int previous = dataStart;
        for (int index = 0; index < count; index++) {
            int start = ReadBoundedOffset(bytes, 4 + index * 4);
            int end = index + 1 < count
                ? ReadBoundedOffset(bytes, 4 + (index + 1) * 4)
                : bytes.Length;
            if (start < dataStart || start < previous || end < start || end > bytes.Length) {
                throw new InvalidDataException("A variable multi-valued PST property contains an invalid element offset.");
            }
            var value = new byte[end - start];
            Buffer.BlockCopy(bytes, start, value, 0, value.Length);
            values[index] = value;
            previous = start;
        }
        return values;
    }

    private static int ReadBoundedOffset(byte[] bytes, int offset) {
        uint value = EmailBinary.ReadUInt32(bytes, offset);
        if (value > int.MaxValue) {
            throw new InvalidDataException("A variable multi-valued PST property offset is out of range.");
        }
        return (int)value;
    }

    private static void EnsurePackedElementSize(byte[] bytes, int elementSize) {
        if (bytes.Length % elementSize != 0) {
            throw new InvalidDataException("A fixed multi-valued PST property has a partial trailing element.");
        }
    }

    // MS-OXCMSG 2.2.1.4 assigns PidTagMessageCodepage to non-Unicode string properties. PidTagInternetCodepage
    // describes the MIME body and is often 65001 while Japanese or Cyrillic Outlook writes STRING8 in its ANSI code page.
    // Attachments and recipient rows carry no code-page properties of their own, so they inherit the message's.
    internal static int ResolveCodePage(IEnumerable<MapiProperty> properties, int? fallbackCodePage = null) =>
        TryResolveCodePage(properties) ?? fallbackCodePage ?? 1252;

    internal static int? TryResolveCodePage(IEnumerable<MapiProperty> properties) {
        foreach (MapiPropertyKey<int> key in CodePageKeys) {
            if (FindFirst(properties, key)?.Value is int value && IsString8CodePage(value)) return value;
        }
        return null;
    }

    private static readonly MapiPropertyKey<int>[] CodePageKeys = {
        MapiKnownProperties.PidTag.MessageCodepage,
        MapiKnownProperties.PidTag.InternetCodepage,
        MapiKnownProperties.PidTag.CodePageId
    };

    private static MapiProperty? FindFirst(IEnumerable<MapiProperty> properties, MapiPropertyKey<int> key) {
        if (properties is not IReadOnlyList<MapiProperty> list) return properties.FirstOrDefault(key.Matches);
        for (int index = 0; index < list.Count; index++) {
            if (key.Matches(list[index])) return list[index];
        }
        return null;
    }

    private static bool IsString8CodePage(int codePage) => codePage > 0 && codePage != 1200 && codePage != 1201;

    /// <summary>Decodes a PST subject that begins with the optional binary prefix marker and length.</summary>
    internal static string? DecodeMarkedSubject(IReadOnlyList<MapiProperty> properties) {
        MapiProperty? subject = properties.GetMapiProperty(MapiKnownProperties.PidTag.Subject);
        if (subject == null || subject.RawData is not { Length: >= 2 } bytes || bytes[0] != 1) return null;

        // MS-PST 2.5.3.1.1.1 stores the marker and length as two CHARs or WCHARs.
        // Skip them before decoding so an ANSI length byte cannot consume subject text in a multibyte code page.
        return subject.PropertyType switch {
            MapiPropertyType.String8 => DecodeString8(bytes, ResolveCodePage(properties), startIndex: 2),
            MapiPropertyType.Unicode when bytes.Length >= 4 && bytes[1] == 0 =>
                Encoding.Unicode.GetString(bytes, 4, bytes.Length - 4).TrimEnd('\0'),
            _ => null
        };
    }

    internal static string DecodeString8(byte[] bytes, int codePage, int startIndex = 0) {
        int count = bytes.Length - startIndex;
        try {
            return OfficeCodePages.GetEncoding(codePage).GetString(bytes, startIndex, count).TrimEnd('\0');
        } catch (ArgumentException) {
            return OfficeCodePages.GetEncoding(1252).GetString(bytes, startIndex, count).TrimEnd('\0');
        } catch (NotSupportedException) {
            return OfficeCodePages.GetEncoding(1252).GetString(bytes, startIndex, count).TrimEnd('\0');
        }
    }
}
