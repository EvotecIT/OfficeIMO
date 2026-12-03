namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads caller-bound scalar report parameters from the recognized native declaration shape.</summary>
internal static class CrystalParameterReader {
    internal static ReportParameter Read(CrystalRecordReader record, IReadOnlyList<CrystalDatabaseField> fields,
        OfficeLegacyImportLimits limits, ref int remainingCharacters) {
        var metadata = record.ReadRecord(0x0071, 0x0700);
        string name = metadata.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        int type = metadata.ReadNarrow();
        Require(name.Length != 0 && name[0] != '@', "Non-report parameter");
        Require(type switch {
            6 => metadata.Matches([0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            11 => metadata.Matches([0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]),
            _ => false
        }, "Parameter value type");

        record.ReadUInt16(); // Field manager identifier. References use the declaration ordinal.
        record.ReadName(limits.MaxTextCharacters, ref remainingCharacters); // Prompt label.
        Require(record.ReadUInt16() == 0, "Parameter prompt options");
        string lookup = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        int lookupPool = record.ReadNarrow();
        int lookupIndex = record.ReadUInt16();
        Require(lookupPool == 0 && (lookup.Length == 0 ? lookupIndex == 0xffff
            : lookupIndex < fields.Count && lookup == fields[lookupIndex].Name), "Parameter lookup reference");
        Require(record.ReadNarrow() == type && record.ReadInt32() == 0, "Parameter kind");

        Require(type == 6
            ? record.Consume([71, 239, 255, 255, 224, 0, 0, 0, 199, 239, 255, 255, 224, 0, 0, 0])
            : record.Consume([64, 239, 255, 192, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]), "Parameter limits");
        Require(record.Consume([0, 0, 0, 1, 0]), "Parameter discrete settings");
        for (int i = 0; i < 16; i++) Require(record.ReadUInt16() == 0xffff, "Parameter range or default");
        Require(record.Consume([0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0]), "Parameter scalar settings");

        Require(record.ReadName(limits.MaxTextCharacters, ref remainingCharacters) == name
            && record.Consume([0, 0, 0, 0, 0, 0, 0, 0, 0])
            && record.ReadName(limits.MaxTextCharacters, ref remainingCharacters) == lookup, "Parameter identity");
        string promptGroup = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        const string prefix = "crobj://";
        Require(promptGroup.StartsWith(prefix, StringComparison.Ordinal)
            && Guid.TryParseExact(promptGroup.Substring(prefix.Length), "B", out _)
            && record.Matches([0, 0, 0, 0]), "Parameter prompt group or optional behavior");
        return type == 6
            ? new ReportParameter(name, typeof(double), value => (double)value is >= -float.MaxValue and <= float.MaxValue)
            : new ReportParameter(name, typeof(string), value => ((string)value).Length <= 65534);
    }

    internal static void ReadPromptDirectory(CrystalRecordReader record, long promptStreamLength) {
        if (promptStreamLength == 0) {
            Require(record.Matches(new byte[32]), "Unexpected prompt metadata");
            return;
        }

        int start = record.ReadInt32();
        int headerLength = record.ReadInt32();
        int valuesStart = record.ReadInt32();
        int valuesLength = record.ReadInt32();
        int choicesStart = record.ReadInt32();
        int choicesLength = record.ReadInt32();
        int textStart = record.ReadInt32();
        int textLength = record.ReadInt32();
        Require(start == 0 && headerLength > 0 && valuesStart == headerLength && valuesLength > 0
            && choicesStart == 0 && choicesLength == 0
            && textStart == (long)valuesStart + valuesLength && (long)textStart + textLength == promptStreamLength
            && record.Remaining == 0, "Prompt manager directory");
    }

    private static void Require(bool accepted, string option) {
        if (!accepted) throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Contents",
            option + " is outside the supported scalar parameter profile.");
    }
}
