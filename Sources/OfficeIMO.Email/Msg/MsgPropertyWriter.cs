using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal static class MsgPropertyWriter {
    internal static void Write(string prefix, MsgPropertyStreamKind kind, IReadOnlyList<MapiProperty> properties,
        int recipientCount, int attachmentCount, MsgNamedPropertyWriter names, IList<OfficeCompoundStream> streams,
        IList<EmailDiagnostic> diagnostics, int string8CodePage, uint objectReserved = 0,
        IReadOnlyDictionary<uint, OfficeCompoundStream>? streamOverrides = null) {
        List<MapiProperty> resolved = MapiPropertySelection.LastByKey(
            WithEncodableStrings(properties, string8CodePage), property => ResolveTag(property, names));
        int headerLength = kind == MsgPropertyStreamKind.TopLevel ? 32 :
            kind == MsgPropertyStreamKind.EmbeddedMessage ? 24 : 8;
        byte[] propertyStream = new byte[checked(headerLength + resolved.Count * 16)];
        if (kind != MsgPropertyStreamKind.ChildObject) {
            MsgBinary.WriteUInt32(propertyStream, 8, unchecked((uint)recipientCount));
            MsgBinary.WriteUInt32(propertyStream, 12, unchecked((uint)attachmentCount));
            MsgBinary.WriteUInt32(propertyStream, 16, unchecked((uint)recipientCount));
            MsgBinary.WriteUInt32(propertyStream, 20, unchecked((uint)attachmentCount));
        }

        for (int index = 0; index < resolved.Count; index++) {
            MapiProperty property = resolved[index];
            uint tag = ResolveTag(property, names);
            int offset = headerLength + index * 16;
            MsgBinary.WriteUInt32(propertyStream, offset, tag);
            MsgBinary.WriteUInt32(propertyStream, offset + 4, property.Flags);
            try {
                if (MsgValueWriter.IsMultiple(property.PropertyType)) {
                    byte[] valueStream = WriteMultiple(prefix, tag, property, streams,
                        string8CodePage);
                    MsgBinary.WriteUInt32(propertyStream, offset + 8, unchecked((uint)valueStream.Length));
                } else if (MsgValueWriter.IsVariable(property.PropertyType)) {
                    if (streamOverrides != null && streamOverrides.TryGetValue(tag,
                            out OfficeCompoundStream? streamOverride)) {
                        if (streamOverride.Length > uint.MaxValue) {
                            throw new OverflowException("A MSG property stream exceeds the CFB v3 property length limit.");
                        }
                        streams.Add(streamOverride);
                        MsgBinary.WriteUInt32(propertyStream, offset + 8, unchecked((uint)streamOverride.Length));
                    } else if (property.PropertyType == MapiPropertyType.Object) {
                        MsgBinary.WriteUInt32(propertyStream, offset + 8, 0xffffffffU);
                        MsgBinary.WriteUInt32(propertyStream, offset + 12, objectReserved);
                    } else {
                        byte[] value = EncodeVariable(property, string8CodePage);
                        streams.Add(new OfficeCompoundStream(MsgBinary.CombinePath(prefix,
                            string.Concat("__substg1.0_", tag.ToString("X8", CultureInfo.InvariantCulture))), value));
                        uint size = unchecked((uint)value.Length);
                        MsgBinary.WriteUInt32(propertyStream, offset + 8, size);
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
        streams.Add(new OfficeCompoundStream(MsgBinary.CombinePath(prefix, "__properties_version1.0"), propertyStream));
    }

    /// <summary>Writes 8-bit strings as Unicode when the code page of the message lacks one of their characters.</summary>
    private static IReadOnlyList<MapiProperty> WithEncodableStrings(IReadOnlyList<MapiProperty> properties, int codePage) {
        MapiProperty[]? result = null;
        for (int index = 0; index < properties.Count; index++) {
            MapiProperty property = properties[index];
            if (property.PropertyType is not (MapiPropertyType.String8 or MapiPropertyType.MultipleString8) ||
                IsEncodable(property, codePage)) continue;
            result ??= properties.ToArray();
            result[index] = new MapiProperty(property.PropertyId,
                property.PropertyType == MapiPropertyType.String8 ? MapiPropertyType.Unicode : MapiPropertyType.MultipleUnicode,
                property.Value, property.Flags, property.Name);
        }
        return result ?? properties;
    }

    private static bool IsEncodable(MapiProperty property, int codePage) {
        if (property.PropertyType == MapiPropertyType.String8 && property.RawData != null) return true;
        try {
            Encoding encoding = MapiStringEncodingContext.GetStrictEncoding(codePage);
            if (property.PropertyType == MapiPropertyType.String8) {
                encoding.GetByteCount(Convert.ToString(property.Value, CultureInfo.InvariantCulture) ?? string.Empty);
            } else {
                foreach (object value in MsgValueWriter.GetMultipleValues(property))
                    encoding.GetByteCount(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
            }
            return true;
        } catch (EncoderFallbackException) {
            return false;
        }
    }

    private static byte[] WriteMultiple(string prefix, uint tag, MapiProperty property,
        IList<OfficeCompoundStream> streams, int string8CodePage) {
        object[] values = MsgValueWriter.GetMultipleValues(property);
        MapiPropertyType itemType = MsgValueWriter.GetMultipleItemType(property.PropertyType);
        string baseName = string.Concat("__substg1.0_", tag.ToString("X8", CultureInfo.InvariantCulture));
        if (property.PropertyType == MapiPropertyType.MultipleBinary ||
            property.PropertyType == MapiPropertyType.MultipleString8 ||
            property.PropertyType == MapiPropertyType.MultipleUnicode) {
            int lengthEntrySize = property.PropertyType == MapiPropertyType.MultipleBinary ? 8 : 4;
            byte[] lengths = new byte[checked(values.Length * lengthEntrySize)];
            for (int index = 0; index < values.Length; index++) {
                var item = new MapiProperty(property.PropertyId, itemType, values[index]);
                byte[] value = EncodeVariable(item, string8CodePage);
                MsgBinary.WriteUInt32(lengths, index * lengthEntrySize, unchecked((uint)value.Length));
                streams.Add(new OfficeCompoundStream(MsgBinary.CombinePath(prefix,
                    string.Concat(baseName, "-", index.ToString("X8", CultureInfo.InvariantCulture))), value));
            }
            streams.Add(new OfficeCompoundStream(MsgBinary.CombinePath(prefix, baseName), lengths));
            return lengths;
        }

        using (MemoryStream output = new MemoryStream()) {
            foreach (object value in values) {
                var item = new MapiProperty(property.PropertyId, itemType, value);
                byte[] bytes = MsgValueWriter.EncodeScalar(item, string8CodePage);
                output.Write(bytes, 0, bytes.Length);
            }
            byte[] result = output.ToArray();
            streams.Add(new OfficeCompoundStream(MsgBinary.CombinePath(prefix, baseName), result));
            return result;
        }
    }

    /// <summary>Encodes a value for its own stream, which is written before the message can change.</summary>
    private static byte[] EncodeVariable(MapiProperty property, int string8CodePage) {
        bool retained = property.RawData != null && property.Value == null;
        if (property.PropertyType == MapiPropertyType.Binary && !retained) {
            return property.Value as byte[] ?? Array.Empty<byte>();
        }
        if (property.PropertyType == MapiPropertyType.Unicode && !retained) {
            string text = Convert.ToString(property.Value, CultureInfo.InvariantCulture) ?? string.Empty;
            byte[] bytes = new byte[checked(Encoding.Unicode.GetByteCount(text) + 2)];
            Encoding.Unicode.GetBytes(text, 0, text.Length, bytes, 0);
            return bytes;
        }
        byte[] value = MsgValueWriter.EncodeScalar(property, string8CodePage);
        if (property.PropertyType == MapiPropertyType.Unicode) return AppendTerminator(value, 2);
        return property.PropertyType == MapiPropertyType.String8 ? AppendTerminator(value, 1) : value;
    }

    private static byte[] AppendTerminator(byte[] value, int count) {
        byte[] result = new byte[value.Length + count];
        Buffer.BlockCopy(value, 0, result, 0, value.Length);
        return result;
    }

    private static uint ResolveTag(MapiProperty property, MsgNamedPropertyWriter names) =>
        ((uint)(property.Name == null ? property.PropertyId : names.GetPropertyId(property.Name)) << 16) |
        (ushort)property.PropertyType;
}
