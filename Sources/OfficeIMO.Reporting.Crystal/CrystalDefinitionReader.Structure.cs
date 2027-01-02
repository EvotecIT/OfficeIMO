namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private readonly List<CrystalCondition> _areaConditions = [];
    private readonly List<CrystalCondition> _objectConditions = [];
    private readonly List<(int Offset, CrystalCondition Condition)> _conditionReferences = [];
    private CrystalSectionProperties? _area;
    private ushort _pairEnd;
    private int _pairOffset;
    private int _areaOffset;
    private int _pairAreas;
    private int? _sectionsLeft;
    private bool? _repeatHeader;
    private bool? _keepGroup;

    // Some linked detail areas place their section list directly between
    // the opening and closing records. Counted areas keep their own boundaries.
    private enum DetailPart { None, PossibleArea, FirstSection, Style, Child, SectionEnd, NextSection }
    private DetailPart _detail;

    private bool ReadDirectDetail(ushort tag, CrystalRecordReader record, int offset) {
        switch (_detail) {
            case DetailPart.PossibleArea:
                _detail = tag == 0x00ff ? DetailPart.FirstSection : DetailPart.None;
                break;
            case DetailPart.NextSection when tag == 0x0087:
                _detail = DetailPart.None;
                _pairEnd = 0;
                _area = null;
                _areaConditions.Clear();
                if (record.Remaining != 0) Unknown(offset);
                return true;
            case DetailPart.FirstSection or DetailPart.NextSection when tag == 0x0095:
                _detail = DetailPart.Style;
                break;
            case DetailPart.Style when tag == 0x00ff:
                _detail = DetailPart.Child;
                if (_section is not { Name.Length: > 0, HeightTwips: > 0 } || _expectedObjects != 1) Unknown(_sectionOffset);
                break;
            case DetailPart.Child when tag == 0x00a3:
                _detail = DetailPart.SectionEnd;
                break;
            case DetailPart.SectionEnd when tag == 0x0096:
                _detail = DetailPart.NextSection;
                break;
            default:
                Unknown(offset);
                _detail = DetailPart.None;
                break;
        }
        return false;
    }

    private bool ReadStructure(CrystalRecordReader record, ushort tag, int offset) {
        switch (tag) {
            case 0x0082 or 0x0084 or 0x0086 or 0x0088:
                FinishStructure();
                _pairEnd = (ushort)(tag + 1);
                _pairOffset = offset;
                _pairAreas = 0;
                if (tag == 0x0086 && _section is null && _item is null) _detail = DetailPart.PossibleArea;
                _repeatHeader = _keepGroup = null;
                if (tag != 0x0088) return CrystalSectionProperties.IsPairBoundary(record);
                if (record.Remaining is not (12 or 24)) return false;
                _repeatHeader = Flag(record);
                _keepGroup = Flag(record);
                int indentation = record.ReadSignedInt32();
                return indentation == 0 && record.SkipEmptyRecord(0x0151)
                    && (record.Remaining == 0 || record.Matches([0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255]));
            case 0x009b when _pairEnd != 0:
                int kind = record.ReadNarrow();
                int index = record.ReadUInt16();
                return record.Remaining == 0 && (index == 0 || kind == 3) && kind == AreaKind();
            case 0x008a when _pairEnd != 0:
                if (_sectionsLeft.HasValue) Unknown(_areaOffset);
                _areaOffset = offset;
                _pairAreas++;
                var area = CrystalSectionProperties.ReadArea(record, budget.Limits.MaxTextCharacters, ref budget.Characters);
                _sectionsLeft = area.Sections;
                if (_pairAreas == 1 && _sectionsLeft == 0 && (_keepGroup == true || _repeatHeader == true)) Unknown(_pairOffset);
                _areaConditions.Clear();
                _area = null;
                return area.Known;
            case 0x009c when _sectionsLeft.HasValue:
            case 0x009d when _section is not null:
                return CrystalSectionProperties.IsFormatBoundary(record, section: tag == 0x009d, AreaKind());
            case 0x00ff when _section is not null || _sectionsLeft.HasValue || _detail == DetailPart.FirstSection:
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
                _repeatHeader = _keepGroup = null;
                return record.Remaining == 0;
            default:
                return false;
        }
    }

    private int? AreaKind() => _pairEnd switch { 0x0083 => 2, 0x0085 => 1, 0x0087 => 4, 0x0089 => 3, _ => null };

    private void FinishStructure() {
        _detail = DetailPart.None;
        if (_pairEnd != 0) Unknown(_pairOffset);
        if (_sectionsLeft.HasValue) Unknown(_areaOffset);
        _sectionsLeft = null;
        _area = null;
        _areaConditions.Clear();
    }

    private void ReadSectionStyle(CrystalRecordReader record, int offset) {
        var format = record.ReadRecord(0x00fe, Schema);
        CrystalSectionProperties style;
        bool legacy = false;
        if (_detail != DetailPart.None) {
            if (!CrystalSectionProperties.TryReadLinked(format, area: _section is null, footer: false,
                allowFieldSelection: false, out style)) throw new NotSupportedException();
        } else {
            style = CrystalSectionProperties.Read(format);
            legacy = format.Remaining == 19;
            if (format.Remaining != 0 && (format.Remaining is not (19 or 24 or 26) ||
                !CrystalSectionProperties.MatchesStyle(format, legacy))) Unknown(offset);
        }

        if (_section is null) {
            // These properties apply to the entire area. Section properties alone cannot express them.
            if (_area.HasValue || style.Keep != 0 && AreaKind() != 1 || style.SuppressBlank != 0 || style.Underlay != 0 ||
                style.Background >= 0) Unknown(offset);
            _area = style;
            ReadConditions(record, legacy ? 12 : 14, _areaConditions, SectionProperty, area: true);
            if (_detail != DetailPart.None && _areaConditions.Count != 0) Unknown(offset);
            return;
        }

        var conditions = new List<CrystalCondition>(_areaConditions);
        foreach (var _ in _areaConditions) budget.Claim();
        ReadConditions(record, legacy ? 12 : 14, conditions, SectionProperty);
        if (_detail != DetailPart.None && (conditions.Count != 1 ||
            conditions[0] is not { Target: CrystalPrintProperty.SectionVisibility, Area: false })) Unknown(offset);
        if (conditions.Count != 0) _section.FormatConditions = new CrystalConditions(conditions);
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

    private static CrystalPrintProperty? SectionProperty(int slot) => slot switch {
        0 => CrystalPrintProperty.SectionVisibility,
        2 => CrystalPrintProperty.NewPageBefore,
        9 => CrystalPrintProperty.SectionBackgroundColor,
        _ => null
    };

    // The layout can precede the formulas. Match the original slot, including empty system
    // entries, without running a formula or conflating two rules with the same display name.
    private void CheckConditionReferences() {
        foreach (var (offset, condition) in _conditionReferences) {
            token.ThrowIfCancellationRequested();
            if (!_propertyFormulas.TryGetValue(condition.Ordinal, out var declaration) || !condition.Matches(declaration))
                Unknown(offset);
        }
    }

    private void ReadConditions(CrystalRecordReader record, int count, List<CrystalCondition> conditions,
        Func<int, CrystalPrintProperty?> property, bool area = false) {
        // Linked details and grids have fixed directories, even if every slot is unset.
        if (record.Remaining == 0 && _detail == DetailPart.None && !_cellType.HasValue && _item?.Kind != CrystalObjectKind.CrossTab) {
            // A standalone date field also requires these directories. Its type can
            // follow the layout, so retain the position until we can resolve it.
            if (_fieldStyle is { } style) style.Invalid ??= style.Current;
            return;
        }
        for (int i = 0; i < count; i++) {
            if (record.Remaining < 8) throw new NotSupportedException();
            int offset = record.Position;
            var reference = Reference(record);
            if (reference == (string.Empty, 0, 0xffff)) continue;
            if (reference.Pool != 1 || property(i) is not { } target) throw new NotSupportedException();
            budget.Claim();
            var condition = new CrystalCondition(target, reference.Name, reference.Index, area);
            conditions.Add(condition);
            _conditionReferences.Add((offset, condition));
        }
        if (record.Remaining != 0) throw new NotSupportedException();
    }
}
