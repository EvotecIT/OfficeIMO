namespace OfficeIMO.Reporting.Crystal;

// The printer and the definition reader both consume the fixed prefix before the versioned
// style properties and the separate conditional formula references.
internal readonly record struct CrystalSectionProperties(int Area, int Header, int Section, int Visible,
    int Show, int Before, int After, int Keep, int SuppressBlank, int Reset, int Bottom, int Underlay, int Background) {
    internal static bool MatchesExtendedStyle(CrystalRecordReader format) =>
        format.Matches([0, 1, .. new byte[9], 1, .. new byte[14]]);

    internal static CrystalSectionProperties Read(CrystalRecordReader record) => new(record.ReadNarrow(),
        record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(),
        record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(), record.ReadUInt16(),
        record.ReadUInt16(), record.ReadSignedInt32());
}

internal sealed partial class CrystalDefinitionReader {
    private readonly List<(string, string)> _areaConditions = [];
    private readonly List<(string, string)> _objectConditions = [];
    private CrystalSectionProperties? _area;
    private ushort _pairEnd;
    private int _pairOffset;
    private int _areaOffset;
    private int _pairAreas;
    private int? _sectionsLeft;
    private bool? _repeatHeader;

    private bool ReadStructure(CrystalRecordReader record, ushort tag, int offset) {
        switch (tag) {
            case 0x0082 or 0x0084 or 0x0086 or 0x0088:
                FinishStructure();
                _pairEnd = (ushort)(tag + 1);
                _pairOffset = offset;
                _pairAreas = 0;
                _repeatHeader = null;
                if (tag != 0x0088) return record.Remaining == 0;
                if (record.Remaining is not (12 or 24)) return false;
                _repeatHeader = Flag(record);
                bool keepGroup = Flag(record);
                int indentation = record.ReadSignedInt32();
                return !keepGroup && indentation == 0 && record.Consume([57, 81, 7, 0])
                    && (record.Remaining == 0 || record.Matches([0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255]));
            case 0x009b when _pairEnd != 0:
                int kind = record.ReadNarrow();
                int index = record.ReadUInt16();
                return record.Remaining == 0 && (index == 0 || kind == 3)
                    && kind == (_pairEnd switch { 0x0083 => 2, 0x0085 => 1, 0x0087 => 4, _ => 3 });
            case 0x008a when _pairEnd != 0:
                if (_sectionsLeft.HasValue) Unknown(_areaOffset);
                _areaOffset = offset;
                _pairAreas++;
                int flags = record.ReadSignedInt32();
                _sectionsLeft = record.ReadUInt16();
                _areaConditions.Clear();
                _area = null;
                return flags == 0 && record.Remaining == 0;
            case 0x009c when _sectionsLeft.HasValue:
            case 0x009d when _section is not null:
                return record.Remaining == 0;
            case 0x00ff when _section is not null || _sectionsLeft.HasValue:
                ReadSectionStyle(record, offset);
                return true;
            case 0x008b when _sectionsLeft.HasValue:
                if (_sectionsLeft != 0 || _section is not null) Unknown(_areaOffset);
                _area = null;
                _areaConditions.Clear();
                _sectionsLeft = null;
                return record.Remaining == 0;
            case 0x0083 or 0x0085 or 0x0087 or 0x0089:
                if (_pairEnd != tag || _pairAreas != 2 || _sectionsLeft.HasValue) Unknown(offset);
                _pairEnd = 0;
                _repeatHeader = null;
                return record.Remaining == 0;
            default:
                return false;
        }
    }

    private void FinishStructure() {
        if (_pairEnd != 0) Unknown(_pairOffset);
        if (_sectionsLeft.HasValue) Unknown(_areaOffset);
        _sectionsLeft = null;
        _area = null;
        _areaConditions.Clear();
    }

    private void ReadSectionStyle(CrystalRecordReader record, int offset) {
        var format = record.ReadRecord(0x00fe, Schema);
        var style = CrystalSectionProperties.Read(format);
        if (style.Visible > 1 || style.Show > 1 || style.Before > 1 || style.After > 1 || style.Keep > 1 ||
            style.SuppressBlank > 1 || style.Reset > 1 || style.Bottom > 1 || style.Underlay > 1 ||
            style.Header > 1 || style.Section > 1 || style.Area is < 1 or > 4 || style.Background is < -1 or > 0xffffff)
            throw new NotSupportedException();

        bool legacy = format.Remaining == 19;
        if (legacy) {
            if (!format.Consume([0, 1, 0, 0, 0, 0, 0, 0]) || budget.Text(format).Length != 0 ||
                !format.Matches([0, 0, 0, 0, 0, 0])) Unknown(offset);
        } else if (format.Remaining == 26) {
            if (!CrystalSectionProperties.MatchesExtendedStyle(format)) Unknown(offset);
        } else if (format.Remaining > 0) {
            if (format.Remaining != 24 || !format.Consume(new byte[8]) || budget.Text(format).Length != 0 ||
                !format.Matches(new byte[11])) Unknown(offset);
        }

        if (_section is null) {
            // These properties apply to the entire area. Section properties alone cannot express them.
            if (_area.HasValue || style.Keep != 0 || style.SuppressBlank != 0 || style.Underlay != 0 ||
                style.Background >= 0) Unknown(offset);
            _area = style;
            ReadConditions(record, legacy ? 12 : 14, _areaConditions, SectionProperty);
            return;
        }

        var conditions = new List<(string, string)>(_areaConditions);
        foreach (var _ in _areaConditions) budget.Claim();
        ReadConditions(record, legacy ? 12 : 14, conditions, SectionProperty);
        _section.Conditions = new ReportReadOnlyList<(string, string)>(conditions);
        _section.Suppressed = style.Visible == 0 || style.Show == 0 || _area is { Visible: 0 } or { Show: 0 };
        _section.NewPageBefore = style.Before == 1 || _area?.Before == 1;
        _section.NewPageAfter = style.After == 1 || _area?.After == 1;
        _section.KeepTogether = style.Keep == 1;
        _section.SuppressIfBlank = style.SuppressBlank == 1;
        _section.ResetPageNumber = style.Reset == 1 || _area?.Reset == 1;
        _section.PrintAtBottom = style.Bottom == 1 || _area?.Bottom == 1;
        _section.Underlay = style.Underlay == 1;
        if (style.Background >= 0) _section.BackgroundRgb = CrystalLayoutReader.ToRgb(style.Background);
    }

    private static string? SectionProperty(int slot) => slot switch {
        0 => "Visibility", 2 => "NewPageBefore", 9 => "BackgroundColor", _ => null
    };

    private void ReadConditions(CrystalRecordReader record, int count, List<(string, string)> conditions,
        Func<int, string?> property) {
        if (record.Remaining == 0) return;
        for (int i = 0; i < count; i++) {
            if (record.Remaining < 8) throw new NotSupportedException();
            var reference = Reference(record);
            if (reference == (string.Empty, 0, 0xffff)) continue;
            if (reference.Pool != 1 || property(i) is not string name) throw new NotSupportedException();
            budget.Claim();
            conditions.Add((name, reference.Name));
        }
        if (record.Remaining != 0) throw new NotSupportedException();
    }
}
