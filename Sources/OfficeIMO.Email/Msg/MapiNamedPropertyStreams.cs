namespace OfficeIMO.Email;

/// <summary>Reads the entry, GUID and string streams that MSG files and PST stores keep their named properties in.</summary>
internal static class MapiNamedPropertyStreams {
    /// <summary>Returns the names by property id. Entries that cannot be read are left out, and <paramref name="report"/>
    /// receives the end of a diagnostic code, the message and the severity. With <paramref name="allowEmptySet"/>, GUID
    /// index 0 stands for the empty property set of a string name.</summary>
    internal static Dictionary<ushort, MapiNamedProperty> Read(byte[] entries, byte[] guids, byte[] strings, bool allowEmptySet,
        Action<string, string, OfficeDiagnosticSeverity> report, CancellationToken token = default) {
        var properties = new Dictionary<ushort, MapiNamedProperty>();
        if (guids.Length % 16 != 0 || entries.Length % 8 != 0)
            report("MALFORMED", "The named-property mapping streams have invalid lengths.", OfficeDiagnosticSeverity.Error);

        // Several entries can share one name, but different names never overlap, so together they fit in their stream.
        var names = new Dictionary<uint, string?>();
        long remainingNameBytes = strings.Length;
        for (int offset = 0; offset <= entries.Length - 8; offset += 8) {
            token.ThrowIfCancellationRequested();
            uint identifier = EmailBinary.ReadUInt32(entries, offset);
            ushort guidAndKind = EmailBinary.ReadUInt16(entries, offset + 4);
            ushort propertyIndex = EmailBinary.ReadUInt16(entries, offset + 6);
            if (propertyIndex > 0x7FFF) {
                report("PROPERTY_INDEX_INVALID", string.Concat("Named-property index ",
                    propertyIndex.ToString(CultureInfo.InvariantCulture), " exceeds the 0x7FFF mapping range and was ignored."),
                    OfficeDiagnosticSeverity.Warning);
                continue;
            }
            var propertyId = (ushort)(0x8000 + propertyIndex);
            bool stringNamed = (guidAndKind & 1) != 0;
            Guid? propertySet = ResolveGuid(guidAndKind >> 1, guids, allowEmptySet && stringNamed);
            if (!propertySet.HasValue) {
                report("GUID_INVALID", string.Concat("Named property 0x", propertyId.ToString("X4", CultureInfo.InvariantCulture),
                    " references an unavailable property-set GUID."), OfficeDiagnosticSeverity.Warning);
                continue;
            }
            if (!stringNamed) {
                properties[propertyId] = new MapiNamedProperty(propertySet.Value, identifier);
                continue;
            }
            if (!names.TryGetValue(identifier, out string? text)) {
                text = ReadName(strings, identifier, ref remainingNameBytes);
                names.Add(identifier, text);
            }
            if (text == null) {
                report("STRING_INVALID", "A string-named property references an invalid string-stream offset.",
                    OfficeDiagnosticSeverity.Warning);
                continue;
            }
            properties[propertyId] = new MapiNamedProperty(propertySet.Value, text);
        }
        return properties;
    }

    private static Guid? ResolveGuid(int guidIndex, byte[] guids, bool allowEmptySet) {
        if (guidIndex == 0) return allowEmptySet ? Guid.Empty : null;
        if (guidIndex == 1) return MapiPropertySets.Mapi;
        if (guidIndex == 2) return MapiPropertySets.PublicStrings;
        int offset = (guidIndex - 3) * 16;
        return offset + 16 > guids.Length ? null : new Guid(EmailBinary.Slice(guids, offset, 16));
    }

    private static string? ReadName(byte[] strings, uint rawOffset, ref long remainingBytes) {
        if (rawOffset > int.MaxValue - 4 || rawOffset + 4 > strings.Length) return null;
        int offset = (int)rawOffset + 4;
        uint length = EmailBinary.ReadUInt32(strings, offset - 4);
        if ((length & 1) != 0 || length > strings.Length - offset || length > remainingBytes) return null;
        remainingBytes -= length;
        return Encoding.Unicode.GetString(strings, offset, (int)length);
    }
}
