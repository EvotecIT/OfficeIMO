namespace OfficeIMO.Reporting.Crystal;

// Driver defaults, paper selection and matrix settings share a prefix and two
// empty records. Decode those once. The meaning of the varying words is only
// established for the combinations below, so keep every other value unresolved.
internal enum CrystalPaperStyle {
    Absent, Unknown, Legacy, LegacyAlternate, LegacyEmbedded, Labels, Eleven, Matrix, GroupedMatrix,
    Standard, Compact, Landscape, DefaultForm, AlternateForm, UngroupedForm, Weekly, NestedLandscape, LetterRectangle
}

internal readonly record struct CrystalPageExtension(CrystalPaperStyle Style, int Length, int Option = 100) {
    internal bool Is(CrystalPaperStyle expected) => Style == expected && Option == 100;

    internal static CrystalPageExtension Read(CrystalRecordReader input) {
        int length = input.Remaining;
        if (length == 0) return default;
        var unknown = new CrystalPageExtension(CrystalPaperStyle.Unknown, length);
        if (length is < 76 or > 103) return unknown;
        try {
            int first = input.ReadSignedInt32();
            if (input.ReadUInt16() != 1 || input.ReadUInt16() != 1 || input.ReadSignedInt32() != 0) return unknown;
            int form = input.ReadUInt16();
            if (input.ReadUInt16() != 0 || input.ReadUInt16() != 1) return unknown;
            int direction = input.ReadUInt16();
            int kind = input.ReadSignedInt32();
            if (input.ReadSignedInt32() != 0 || input.ReadSignedInt32() != 0 || input.ReadUInt16() != 1
                || input.ReadUInt16() != 0 || input.ReadSignedInt32() != 100 || input.ReadSignedInt32() != 0
                || input.ReadUInt16() != 1 || input.ReadUInt16() != 1 || input.ReadSignedInt32() != 0) return unknown;

            // The longer layout has an additional qualifier on both marker headers.
            // Their widths differ from the compact XI records.
            int firstHeader = input.PeekByte(0);
            if (input.ReadRecord(0x0151, 0x0700).Remaining != 0 || input.ReadSignedInt32() != 0 ||
                !input.Consume([1, 0]) || input.ReadSignedInt32() != 0) return unknown;
            int secondHeader = input.PeekByte(0);
            if (input.ReadRecord(0x0165, 0x0700).Remaining != 0 || input.ReadSignedInt32() != 0) return unknown;
            int rotate = input.ReadUInt16();

            if (length == 80 && input.Remaining == 0 && rotate == 0) {
                return new((first, form, direction, kind) switch {
                    (1, 1, 0, 3) => CrystalPaperStyle.Legacy,
                    (1, 0, 0, 3) => CrystalPaperStyle.LegacyAlternate,
                    (0, 1, 0, 2) => CrystalPaperStyle.LegacyEmbedded,
                    _ => CrystalPaperStyle.Unknown
                }, length);
            }
            if (first != 1) return unknown;
            int option = input.ReadSignedInt32();
            int group = input.ReadSignedInt32();
            if (input.ReadUInt16() != 0) return unknown;
            int rectangle = input.PeekByte(0);
            input.Skip(1);
            if (input.ReadUInt16() != 0) return unknown;

            if (input.Remaining == 0 && option == 100 && rotate == 1) {
                return new((form, direction, kind, group, rectangle) switch {
                    (1, 0, 3, 1, 0) => CrystalPaperStyle.Labels,
                    (1, 1, 4, 1, 1) when length == 93 => CrystalPaperStyle.Eleven,
                    (0, 0, 3, 1, 1) when length == 93 => CrystalPaperStyle.Matrix,
                    (0, 0, 3, 0, 1) when length == 93 => CrystalPaperStyle.GroupedMatrix,
                    _ => CrystalPaperStyle.Unknown
                }, length);
            }
            if (length is not (101 or 103) || firstHeader != 0x39 || secondHeader != 0xf9 ||
                group != 1 || rectangle != 0 || input.ReadUInt16() != 1 || input.ReadUInt16() != 1 ||
                input.ReadUInt16() != 1 || input.ReadUInt16() != 0 || length == 103 && input.ReadUInt16() != 0
                || input.Remaining != 0) return unknown;

            // 101 and 103 differ only in the terminal padding word. Layout still
            // checks which paper and driver can use the shorter representation.
            return new((form, direction, kind, rotate) switch {
                (1, 1, 3, 0) when length == 103 => CrystalPaperStyle.Standard,
                (1, 0, 3, 0) => CrystalPaperStyle.Compact,
                (1, 0, 3, 1) => CrystalPaperStyle.Landscape,
                (0, 0, 3, 1) when length == 101 => CrystalPaperStyle.LetterRectangle,
                (0, 0, 3, 0) when length == 103 => CrystalPaperStyle.UngroupedForm,
                (0, 0, 4, 0) when length == 103 => CrystalPaperStyle.DefaultForm,
                (0, 1, 4, 0) when length == 103 => CrystalPaperStyle.AlternateForm,
                (0, 0, 5, 0) when length == 103 => CrystalPaperStyle.Weekly,
                (0, 1, 10, 0) when length == 103 => CrystalPaperStyle.NestedLandscape,
                _ => CrystalPaperStyle.Unknown
            }, length, option);
        } catch (Exception error) when (error is InvalidDataException or NotSupportedException) {
            return unknown;
        }
    }
}
