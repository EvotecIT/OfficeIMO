using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal static class MsgPropertyWriter {
    private const string ValueStreamPrefix = "__substg1.0_";

    internal static void Write(string prefix, MsgPropertyStreamKind kind, IReadOnlyList<MapiProperty> properties,
        int recipientCount, int attachmentCount, MsgNamedPropertyWriter names, IList<OfficeCompoundStream> streams,
        IList<EmailDiagnostic> diagnostics, int string8CodePage, uint objectReserved = 0,
        IReadOnlyDictionary<uint, OfficeCompoundStream>? streamOverrides = null) {
        List<MapiProperty> resolved = MapiPropertySelection.LastByKey(
            MapiStringEncodingContext.WithEncodableStrings(properties, string8CodePage), property => ResolveTag(property, names));
        int headerLength = kind == MsgPropertyStreamKind.TopLevel ? 32 :
            kind == MsgPropertyStreamKind.EmbeddedMessage ? 24 : 8;
        byte[] propertyStream = new byte[checked(headerLength + resolved.Count * 16)];
        if (kind != MsgPropertyStreamKind.ChildObject) {
            EmailBinary.WriteUInt32(propertyStream, 8, unchecked((uint)recipientCount));
            EmailBinary.WriteUInt32(propertyStream, 12, unchecked((uint)attachmentCount));
            EmailBinary.WriteUInt32(propertyStream, 16, unchecked((uint)recipientCount));
            EmailBinary.WriteUInt32(propertyStream, 20, unchecked((uint)attachmentCount));
        }

        for (int index = 0; index < resolved.Count; index++) {
            MapiProperty property = resolved[index];
            uint tag = ResolveTag(property, names);
            int offset = headerLength + index * 16;
            EmailBinary.WriteUInt32(propertyStream, offset, tag);
            EmailBinary.WriteUInt32(propertyStream, offset + 4, property.Flags);
            try {
                if (MsgValueWriter.IsMultiple(property.PropertyType)) {
                    byte[] valueStream = WriteMultiple(prefix, tag, property, streams,
                        string8CodePage);
                    EmailBinary.WriteUInt32(propertyStream, offset + 8, unchecked((uint)valueStream.Length));
                } else if (MsgValueWriter.IsVariable(property.PropertyType)) {
                    if (streamOverrides != null && streamOverrides.TryGetValue(tag,
                            out OfficeCompoundStream? streamOverride)) {
                        if (streamOverride.Length > uint.MaxValue) {
                            throw new OverflowException("A MSG property stream exceeds the CFB v3 property length limit.");
                        }
                        streams.Add(streamOverride);
                        EmailBinary.WriteUInt32(propertyStream, offset + 8, unchecked((uint)streamOverride.Length));
                    } else if (property.PropertyType == MapiPropertyType.Object) {
                        EmailBinary.WriteUInt32(propertyStream, offset + 8, 0xffffffffU);
                        EmailBinary.WriteUInt32(propertyStream, offset + 12, objectReserved);
                    } else {
                        int terminator = TerminatorLength(property.PropertyType);
                        byte[] value = EncodeVariable(property, string8CodePage);
                        // The stream must not be empty, or Outlook does not open the file. An empty text is one null character.
                        if (value.Length == 0) value = AppendTerminator(value, terminator);
                        streams.Add(new OfficeCompoundStream(GetStreamPath(prefix, tag), value));
                        // MS-OXMSG 2.4.2.2: the size counts a terminating null character that the stream does not hold.
                        uint size = unchecked((uint)(value.Length + terminator));
                        EmailBinary.WriteUInt32(propertyStream, offset + 8, size);
                    }
                } else {
                    MsgValueWriter.WriteFixedValue(property, propertyStream, offset + 8);
                }
            } catch (Exception ex) when (ex is ArgumentException || ex is InvalidCastException ||
                ex is FormatException || ex is NotSupportedException || ex is OverflowException) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_PROPERTY_WRITE_INVALID",
                    string.Concat("Property 0x", tag.ToString("X8", CultureInfo.InvariantCulture),
                        " could not be serialized: ", ex.Message), OfficeDiagnosticSeverity.Error, prefix));
            }
        }
        streams.Add(new OfficeCompoundStream(EmailBinary.CombinePath(prefix, "__properties_version1.0"), propertyStream));
    }

    private static byte[] WriteMultiple(string prefix, uint tag, MapiProperty property,
        IList<OfficeCompoundStream> streams, int string8CodePage) {
        object[] values = MsgValueWriter.GetMultipleValues(property);
        MapiPropertyType itemType = MsgValueWriter.GetMultipleItemType(property.PropertyType);
        string baseName = string.Concat(ValueStreamPrefix, tag.ToString("X8", CultureInfo.InvariantCulture));
        if (property.PropertyType == MapiPropertyType.MultipleBinary ||
            property.PropertyType == MapiPropertyType.MultipleString8 ||
            property.PropertyType == MapiPropertyType.MultipleUnicode) {
            int lengthEntrySize = property.PropertyType == MapiPropertyType.MultipleBinary ? 8 : 4;
            byte[] lengths = new byte[checked(values.Length * lengthEntrySize)];
            for (int index = 0; index < values.Length; index++) {
                var item = new MapiProperty(property.PropertyId, itemType, values[index]);
                // Unlike a single string, each value of a list is stored with its null character.
                byte[] value = AppendTerminator(EncodeVariable(item, string8CodePage), TerminatorLength(itemType));
                EmailBinary.WriteUInt32(lengths, index * lengthEntrySize, unchecked((uint)value.Length));
                streams.Add(new OfficeCompoundStream(EmailBinary.CombinePath(prefix,
                    string.Concat(baseName, "-", index.ToString("X8", CultureInfo.InvariantCulture))), value));
            }
            streams.Add(new OfficeCompoundStream(EmailBinary.CombinePath(prefix, baseName), lengths));
            return lengths;
        }

        using (MemoryStream output = new MemoryStream()) {
            foreach (object value in values) {
                var item = new MapiProperty(property.PropertyId, itemType, value);
                byte[] bytes = MsgValueWriter.EncodeScalar(item, string8CodePage);
                output.Write(bytes, 0, bytes.Length);
            }
            byte[] result = output.ToArray();
            streams.Add(new OfficeCompoundStream(EmailBinary.CombinePath(prefix, baseName), result));
            return result;
        }
    }

    /// <summary>Encodes a value for its own stream, which is written before the message can change.</summary>
    private static byte[] EncodeVariable(MapiProperty property, int string8CodePage) {
        bool retained = property.RawData != null && property.Value == null;
        if (property.PropertyType == MapiPropertyType.Binary && !retained) {
            return property.Value as byte[] ?? Array.Empty<byte>();
        }
        return MsgValueWriter.EncodeScalar(property, string8CodePage);
    }

    private static int TerminatorLength(MapiPropertyType type) =>
        type == MapiPropertyType.Unicode ? 2 : type == MapiPropertyType.String8 ? 1 : 0;

    private static byte[] AppendTerminator(byte[] value, int count) {
        if (count == 0) return value;
        byte[] result = new byte[value.Length + count];
        Buffer.BlockCopy(value, 0, result, 0, value.Length);
        return result;
    }

    /// <summary>Returns the path of the stream that holds a value: the storage, "__substg1.0_" and the tag in hexadecimal.</summary>
    private static string GetStreamPath(string prefix, uint tag) {
#if NET
        return string.Create(prefix.Length + (prefix.Length == 0 ? 0 : 1) + ValueStreamPrefix.Length + 8, (prefix, tag), static (path, source) => {
            if (source.prefix.Length > 0) {
                source.prefix.CopyTo(path);
                path[source.prefix.Length] = '/';
                path = path.Slice(source.prefix.Length + 1);
            }
            ValueStreamPrefix.CopyTo(path);
            source.tag.TryFormat(path.Slice(ValueStreamPrefix.Length), out _, "X8", CultureInfo.InvariantCulture);
        });
#else
        return EmailBinary.CombinePath(prefix, string.Concat(ValueStreamPrefix, tag.ToString("X8", CultureInfo.InvariantCulture)));
#endif
    }

    private static uint ResolveTag(MapiProperty property, MsgNamedPropertyWriter names) =>
        ((uint)(property.Name == null ? property.PropertyId : names.GetPropertyId(property.Name)) << 16) |
        (ushort)property.PropertyType;
}
