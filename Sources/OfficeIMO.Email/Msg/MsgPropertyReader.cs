using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal enum MsgPropertyStreamKind {
    TopLevel,
    EmbeddedMessage,
    ChildObject
}

internal static class MsgPropertyReader {
    // Smaller values cost no more to decode again than to remember.
    private const int RepeatedValueBytes = 4096;

    /// <summary>Reads the properties of one object. A caller that only looks at the attachment data and then removes it from the
    /// properties sets <paramref name="discardsAttachmentData"/>, and the value is then no copy of its own.</summary>
    internal static List<MapiProperty> Read(OfficeCompoundFile compound, string prefix, MsgPropertyStreamKind kind,
        MsgNamedPropertyMap names, MsgParserState state, MapiStringEncodingContext? inheritedEncoding,
        out MapiStringEncodingContext encoding, bool discardsAttachmentData = false) {
        string propertyPath = EmailBinary.CombinePath(prefix, "__properties_version1.0");
        var result = new List<MapiProperty>();
        if (!compound.Streams.TryGetValue(propertyPath, out byte[]? propertyStream)) {
            state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_PROPERTIES_MISSING",
                "The required MSG property stream is missing.", OfficeDiagnosticSeverity.Error, prefix));
            encoding = inheritedEncoding ?? MapiStringEncodingContext.Resolve(Array.Empty<byte>(), 0, null);
            return result;
        }

        int headerLength = kind == MsgPropertyStreamKind.TopLevel ? 32 :
            kind == MsgPropertyStreamKind.EmbeddedMessage ? 24 : 8;
        if (propertyStream.Length < headerLength) {
            state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_PROPERTIES_TRUNCATED",
                "The MSG property stream header is truncated.", OfficeDiagnosticSeverity.Error, propertyPath));
            encoding = inheritedEncoding ?? MapiStringEncodingContext.Resolve(Array.Empty<byte>(), 0, null);
            return result;
        }
        int remainder = propertyStream.Length - headerLength;
        if (remainder % 16 != 0) {
            int completeLength = headerLength + remainder / 16 * 16;
            bool hasNonZeroTail = propertyStream.Skip(completeLength).Any(value => value != 0);
            if (hasNonZeroTail) {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_PROPERTIES_MISALIGNED",
                    "The MSG property stream has a trailing nonzero partial entry.", OfficeDiagnosticSeverity.Warning, propertyPath));
            }
        }

        encoding = MapiStringEncodingContext.Resolve(propertyStream, headerLength, inheritedEncoding);
        int count = remainder / 16;
        // A tag names one stream, so a stream that repeats a tag would decode the same bytes again for each 16-byte entry.
        Dictionary<uint, (object? Value, byte[]? Raw)>? decoded = null;
        Dictionary<uint, (SharedBytes.Member Value, SharedBytes.Member Raw)>? shared = null;
        result.Capacity = Math.Min(count, state.Options.MaxMapiProperties);
        for (int index = 0; index < count; index++) {
            state.ThrowIfCancellationRequested();
            int offset = headerLength + index * 16;
            uint tag = EmailBinary.ReadUInt32(propertyStream, offset);
            uint flags = EmailBinary.ReadUInt32(propertyStream, offset + 4);
            ushort propertyId = unchecked((ushort)(tag >> 16));
            MapiPropertyType type = (MapiPropertyType)unchecked((ushort)tag);
            // Fixed values are stored in the property stream; only the others have a stream of their own to name.
            bool hasStream = IsVariable(type) || IsMultiple(type);
            string valuePath = hasStream ? GetValuePath(prefix, tag) : string.Empty;
            object? value = null;
            byte[]? raw = null;
            (SharedBytes.Member Value, SharedBytes.Member Raw) sharedValue = default;

            try {
                if (hasStream) {
                    if (type == MapiPropertyType.Object) {
                        raw = null;
                    } else if (decoded != null && decoded.TryGetValue(tag, out (object? Value, byte[]? Raw) known)) {
                        (value, raw) = known;
                    } else if (shared != null && shared.TryGetValue(tag, out sharedValue)) {
                        // An earlier entry has the same bytes.
                    } else if (compound.Streams.TryGetValue(valuePath, out byte[]? streamBytes) &&
                        type == MapiPropertyType.Binary && streamBytes.Length >= RepeatedValueBytes && !discardsAttachmentData) {
                        var bytes = new SharedBytes(state.TakeStream(streamBytes));
                        sharedValue = (bytes.Share(), bytes.Share());
                        shared ??= new Dictionary<uint, (SharedBytes.Member Value, SharedBytes.Member Raw)>();
                        shared.Add(tag, sharedValue);
                    } else if (streamBytes != null) {
                        raw = IsMultiple(type) ? streamBytes : TrimStringTerminator(type, streamBytes);
                        value = IsMultiple(type)
                            ? DecodeMultiple(type, streamBytes, compound, valuePath, encoding, state)
                            : discardsAttachmentData && type == MapiPropertyType.Binary &&
                                MapiKnownProperties.PidTag.AttachData.MatchesIdentity(propertyId) ? streamBytes
                            : DecodeScalar(type, streamBytes, encoding, state, valuePath);
                        if (streamBytes.Length >= RepeatedValueBytes || IsMultiple(type)) {
                            decoded ??= new Dictionary<uint, (object? Value, byte[]? Raw)>();
                            decoded.Add(tag, (value, raw));
                        }
                    } else {
                        state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_PROPERTY_STREAM_MISSING",
                            string.Concat("Property stream ", GetValuePath(string.Empty, tag), " is missing."),
                            OfficeDiagnosticSeverity.Warning, valuePath, OfficeConversionLossKind.Omission));
                    }
                } else {
                    raw = EmailBinary.Slice(propertyStream, offset + 8, 8);
                    value = DecodeScalar(type, raw, encoding, state, propertyPath);
                }
            } catch (Exception ex) when (ex is InvalidDataException || ex is ArgumentException || ex is OverflowException) {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_PROPERTY_INVALID",
                    string.Concat("Property 0x", tag.ToString("X8", CultureInfo.InvariantCulture), " could not be decoded: ", ex.Message),
                    OfficeDiagnosticSeverity.Warning, GetValuePath(prefix, tag),
                    OfficeConversionLossKind.Omission));
            }

            bool attachmentPayload = MapiKnownProperties.PidTag.AttachData.MatchesIdentity(propertyId) &&
                prefix.IndexOf("__attach_version1.0_#", StringComparison.OrdinalIgnoreCase) >= 0;
            state.CountProperty(attachmentPayload ? 0 : sharedValue.Raw?.Length ?? raw?.Length ?? 0);
            var property = new MapiProperty(propertyId, type, value, flags, names.Get(propertyId)) { RawData = raw };
            if (sharedValue.Raw != null) property.SetSharedValue(sharedValue.Value!, sharedValue.Raw);
            result.Add(property);
        }
        return result;
    }

    private static string GetValuePath(string prefix, uint tag) {
#if NET8_0_OR_GREATER
        return prefix.Length == 0
            ? string.Create(CultureInfo.InvariantCulture, stackalloc char[32], $"__substg1.0_{tag:X8}")
            : string.Create(CultureInfo.InvariantCulture, stackalloc char[128], $"{prefix}/__substg1.0_{tag:X8}");
#else
        return EmailBinary.CombinePath(prefix, string.Concat("__substg1.0_", tag.ToString("X8", CultureInfo.InvariantCulture)));
#endif
    }

    private static byte[] TrimStringTerminator(MapiPropertyType type, byte[] value) {
        int terminatorLength = type == MapiPropertyType.Unicode ? 2 :
            type == MapiPropertyType.String8 ? 1 : 0;
        if (terminatorLength == 0 || value.Length < terminatorLength) return value;
        for (int index = value.Length - terminatorLength; index < value.Length; index++) {
            if (value[index] != 0) return value;
        }
        return EmailBinary.Slice(value, 0, value.Length - terminatorLength);
    }

    private static object? DecodeScalar(MapiPropertyType type, byte[] bytes, MapiStringEncodingContext encoding,
        MsgParserState state, string location) {
        switch (type) {
            case MapiPropertyType.Unspecified:
            case MapiPropertyType.Null:
                return null;
            case MapiPropertyType.Integer16:
                return EmailBinary.ReadInt16(bytes, 0);
            case MapiPropertyType.Integer32:
            case MapiPropertyType.ErrorCode:
                return EmailBinary.ReadInt32(bytes, 0);
            case MapiPropertyType.Floating32:
                return EmailBinary.ReadSingle(bytes, 0);
            case MapiPropertyType.Floating64:
                return EmailBinary.ReadDouble(bytes, 0);
            case MapiPropertyType.Currency:
                return EmailBinary.ReadInt64(bytes, 0) / 10000m;
            case MapiPropertyType.FloatingTime:
                return DateTime.FromOADate(EmailBinary.ReadDouble(bytes, 0));
            case MapiPropertyType.Boolean:
                return EmailBinary.ReadUInt16(bytes, 0) != 0;
            case MapiPropertyType.Integer64:
                return EmailBinary.ReadInt64(bytes, 0);
            case MapiPropertyType.String8:
                return encoding.Decode(bytes, state.Diagnostics, location).TrimEnd('\0');
            case MapiPropertyType.Unicode:
                return EmailBinary.ReadUnicode(bytes);
            case MapiPropertyType.Time:
                return DecodeFileTime(EmailBinary.ReadInt64(bytes, 0));
            case MapiPropertyType.Guid:
                return bytes.Length < 16 ? throw new InvalidDataException("A GUID property is shorter than 16 bytes.") : new Guid(EmailBinary.Slice(bytes, 0, 16));
            case MapiPropertyType.Binary:
                return (byte[])bytes.Clone();
            default:
                return (byte[])bytes.Clone();
        }
    }

    private static object[] DecodeMultiple(MapiPropertyType type, byte[] lengthOrValueStream,
        OfficeCompoundFile compound, string location, MapiStringEncodingContext encoding, MsgParserState state) {
        if (type == MapiPropertyType.MultipleString8 || type == MapiPropertyType.MultipleUnicode ||
            type == MapiPropertyType.MultipleBinary) {
            int entrySize = type == MapiPropertyType.MultipleBinary ? 8 : 4;
            int count = lengthOrValueStream.Length / entrySize;
            var values = new object[count];
            int missing = 0;
            string firstMissing = string.Empty;
            MapiPropertyType scalarType = type == MapiPropertyType.MultipleBinary ? MapiPropertyType.Binary :
                type == MapiPropertyType.MultipleUnicode ? MapiPropertyType.Unicode : MapiPropertyType.String8;
            for (int index = 0; index < count; index++) {
                state.ThrowIfCancellationRequested();
                uint declaredLength = EmailBinary.ReadUInt32(lengthOrValueStream, index * entrySize);
                string itemPath = string.Concat(location, "-", index.ToString("X8", CultureInfo.InvariantCulture));
                if (!compound.Streams.TryGetValue(itemPath, out byte[]? itemBytes)) {
                    if (missing++ == 0) firstMissing = itemPath;
                    values[index] = Array.Empty<byte>();
                    continue;
                }
                if (declaredLength != itemBytes.Length) {
                    state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_MULTIVALUE_LENGTH_MISMATCH",
                        string.Concat("Declared length ", declaredLength.ToString(CultureInfo.InvariantCulture),
                            " differs from stream length ", itemBytes.Length.ToString(CultureInfo.InvariantCulture), "."),
                        OfficeDiagnosticSeverity.Warning, itemPath));
                }
                state.CountDecodedBytes(itemBytes.Length);
                values[index] = DecodeScalar(scalarType, itemBytes, encoding, state, itemPath) ?? Array.Empty<byte>();
            }
            if (missing != 0) {
                string name = firstMissing.Substring(firstMissing.LastIndexOf('/') + 1);
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_MULTIVALUE_STREAM_MISSING",
                    missing == 1
                        ? string.Concat("Multiple-value stream ", name, " is missing.")
                        : string.Concat("Multiple-value stream ", name, " and ",
                            (missing - 1).ToString(CultureInfo.InvariantCulture), " more of the same property are missing."),
                    OfficeDiagnosticSeverity.Warning, firstMissing, OfficeConversionLossKind.Omission));
            }
            return values;
        }

        MapiPropertyType itemType = GetMultipleItemType(type);
        int itemSize = GetFixedSize(itemType);
        if (itemSize == 0 || lengthOrValueStream.Length % itemSize != 0) {
            throw new InvalidDataException("A fixed multiple-value property has an invalid stream length.");
        }
        var fixedValues = new object[lengthOrValueStream.Length / itemSize];
        for (int index = 0; index < fixedValues.Length; index++) {
            state.ThrowIfCancellationRequested();
            fixedValues[index] = DecodeScalar(itemType, EmailBinary.Slice(lengthOrValueStream, index * itemSize, itemSize),
                encoding, state, location) ?? 0;
        }
        return fixedValues;
    }

    private static MapiPropertyType GetMultipleItemType(MapiPropertyType type) {
        return (MapiPropertyType)((ushort)type & 0x0fff);
    }

    private static int GetFixedSize(MapiPropertyType type) {
        switch (type) {
            case MapiPropertyType.Integer16:
            case MapiPropertyType.Boolean:
                return 2;
            case MapiPropertyType.Integer32:
            case MapiPropertyType.ErrorCode:
            case MapiPropertyType.Floating32:
                return 4;
            case MapiPropertyType.Guid:
                return 16;
            default:
                return 8;
        }
    }

    private static bool IsVariable(MapiPropertyType type) {
        return type == MapiPropertyType.String8 || type == MapiPropertyType.Unicode ||
            type == MapiPropertyType.Binary || type == MapiPropertyType.Guid || type == MapiPropertyType.Object;
    }

    private static bool IsMultiple(MapiPropertyType type) => (((ushort)type) & 0x1000) != 0;

    private static DateTimeOffset DecodeFileTime(long fileTime) {
        return new DateTimeOffset(DateTime.FromFileTimeUtc(fileTime), TimeSpan.Zero);
    }
}
