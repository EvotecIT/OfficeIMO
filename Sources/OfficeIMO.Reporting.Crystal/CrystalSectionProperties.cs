namespace OfficeIMO.Reporting.Crystal;

// The printer and the definition reader both consume the fixed prefix before the versioned
// style properties and the separate conditional formula references.
internal readonly record struct CrystalSectionProperties(int Area, int Header, int Section, int Visible,
    int Show, int Before, int After, int Keep, int SuppressBlank, int Reset, int Bottom, int Underlay, int Background) {
    internal static CrystalSectionProperties Read(CrystalRecordReader record) {
        var style = new CrystalSectionProperties(record.ReadNarrow(),
            record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(),
            record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(),
            record.ReadUInt16(), record.ReadSignedInt32());
        if (style.Visible > 1 || style.Show > 1 || style.Before > 1 || style.After > 1 || style.Keep > 1 ||
            style.SuppressBlank > 1 || style.Reset > 1 || style.Bottom > 1 || style.Underlay > 1 ||
            style.Header > 1 || style.Section > 1 || style.Area is < 1 or > 4 || style.Background is < -1 or > 0xffffff)
            throw new NotSupportedException("Unknown Crystal section properties.");
        return style;
    }

    // A linked area has no paint of its own. Its detail or footer uses the
    // extended directory and either a visibility condition or field selection.
    internal static bool TryReadLinked(CrystalRecordReader format, bool area, bool footer,
        bool allowFieldSelection, out CrystalSectionProperties style) {
        style = default;
        if (format.Remaining != 53 || format.PeekByte(0) is not (2 or 4)) return false;
        try {
            style = Read(format);
        } catch (NotSupportedException) {
            return false;
        }
        int visible = area ? 1 : allowFieldSelection ? style.Visible : 0;
        return style == new CrystalSectionProperties(footer ? 2 : 4, footer ? 0 : 1, area ? 0 : 1, visible,
            Show: 1, Before: 0, After: 0, Keep: area ? 0 : 1, SuppressBlank: 0, Reset: 0, Bottom: 0, Underlay: 0, Background: -1)
            && MatchesStyle(format, legacy: false, requireExtended: true);
    }

    internal static bool MatchesStyle(CrystalRecordReader format, bool legacy, bool requireExtended = false) {
        // The extended style also occurs on linked detail and footer sections.
        if (!legacy && (requireExtended || format.Remaining == 26))
            return format.Matches([0, 1, .. new byte[9], 1, .. new byte[14]]);

        // Both styles have a flag block and an empty style name. Only the longer
        // style carries the extra options and the per-page record limit.
        if (format.Remaining < (legacy ? 19 : 24))
            throw new InvalidDataException("A Crystal section format exceeds its payload bounds.");
        return format.Consume(legacy ? [0, 1, 0, 0, 0, 0, 0, 0] : new byte[8])
            && format.Consume([0, 0, 0, 1, 0])
            && format.Matches(new byte[legacy ? 6 : 11]);
    }

    internal static (int Sections, bool Known) ReadArea(CrystalRecordReader record) {
        int flags = record.ReadSignedInt32();
        int count = record.ReadUInt16();
        return (count, flags == 0 && record.Remaining == 0);
    }

    internal static (int Height, int Objects, string Name, bool Known) ReadHeader(CrystalRecordReader record,
        int maxCharacters, ref int remainingCharacters) {
        int height = record.ReadInt32();
        int flags = record.ReadUInt16();
        int count = record.ReadUInt16();
        string name = record.Remaining == 0 ? string.Empty : record.ReadName(maxCharacters, ref remainingCharacters);
        return (height, count, name, flags == 0 && record.Remaining == 0);
    }
}
