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

    internal static (int Sections, bool Known) ReadArea(CrystalRecordReader record,
        int maxCharacters, ref int remainingCharacters) {
        int flags = record.ReadSignedInt32();
        int count = record.ReadUInt16();
        if (record.Remaining != 0) record.ReadName(maxCharacters, ref remainingCharacters, utf8Text: true);
        return (count, flags == 0 && HasDefaultTail(record));
    }

    internal static (int Height, int Objects, string Name, bool Known) ReadHeader(CrystalRecordReader record,
        int maxCharacters, ref int remainingCharacters) {
        int height = record.ReadInt32();
        int flags = record.ReadUInt16();
        int count = record.ReadUInt16();
        string name = record.Remaining == 0 ? string.Empty : record.ReadName(maxCharacters, ref remainingCharacters, utf8Text: true);
        // The report wizards mark the sections they create. The mark has no effect on the page.
        return (height, count, name, flags <= 1 && HasDefaultTail(record));
    }

    // Areas and sections end with an unset reference, an empty marker and a zero option.
    private static bool HasDefaultTail(CrystalRecordReader record) => record.Remaining == 0
        || record.Consume([255, 255, 255, 255]) && record.SkipEmptyRecord(0x0151) && record.Matches([0, 0]);

    // A pair of areas opens with an empty marker. The detail pair has one more default option.
    internal static bool IsPairBoundary(CrystalRecordReader record) {
        if (record.Remaining == 0) return true;
        if (record.PeekByte(0) == 0 && !record.Consume([0, 1])) return false;
        return record.SkipEmptyRecord(0x0151) && record.Remaining == 0;
    }

    // The boundary before an area or a section repeats its kind, group and position.
    internal static bool IsFormatBoundary(CrystalRecordReader record, bool section, int? areaKind = null) {
        if (record.Remaining == 0) return true;
        var area = section ? record.ReadRecord(0x009c, 0x0700) : record;
        var kind = area.ReadRecord(0x009b, 0x0700);
        int value = kind.ReadNarrow();
        kind.ReadUInt16();
        bool known = (areaKind is null ? value is >= 1 and <= 4 : value == areaKind) && kind.Remaining == 0
            && area.ReadUInt16() <= 1 && area.Remaining == 0;
        if (section) record.ReadUInt16();
        return known && record.Remaining == 0;
    }
}
