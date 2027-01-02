using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed record CrystalCrossTabAxisBinding(CrystalDatabaseField Field, ReportCrossTabGrouping Grouping);
internal sealed record CrystalCrossTabMeasureBinding(CrystalDatabaseField Field, int Ordinal, ReportCrossTabOperation Operation);

internal sealed record CrystalCrossTabBinding(int ObjectKey, IReadOnlyList<CrystalCrossTabAxisBinding> Rows,
    IReadOnlyList<CrystalCrossTabAxisBinding> Columns, IReadOnlyList<CrystalCrossTabMeasureBinding> Measures) {
    internal ReportCrossTab Definition { get; } = new(CrystalLayoutReader.DatasetName,
        Rows.Select(axis => new ReportCrossTabAxis(axis.Field.Name, axis.Grouping)).ToArray(),
        Columns.Select(axis => new ReportCrossTabAxis(axis.Field.Name, axis.Grouping)).ToArray(),
        Measures.Select(measure => new ReportCrossTabMeasure(measure.Field.Name, measure.Operation,
            measure.Field.Type == CrystalSavedFieldType.Number)).ToArray());

    internal CrystalDatabaseField RowField => Rows[0].Field;
    internal CrystalDatabaseField ColumnField => Columns[0].Field;
    internal CrystalDatabaseField ValueField => Measures[0].Field;
    internal int SummaryOrdinal => Measures[0].Ordinal;
    internal ReportCrossTabGrouping ColumnGrouping => Columns[0].Grouping;
    internal bool IsIntegerRowSum => Definition.IsSimpleSum && RowField.Type == CrystalSavedFieldType.Int32
        && ColumnField.Type == CrystalSavedFieldType.String && ValueField.Type == CrystalSavedFieldType.Number
        && Rows[0].Grouping == ReportCrossTabGrouping.FieldValue && ColumnGrouping == ReportCrossTabGrouping.FieldValue;
}

internal sealed partial class CrystalReportProgram {
    private enum Axis { Row = 1, Column = 2 }

    private sealed record CrossTabAxis(CrystalDatabaseField Field, string OrderFormula, int FormulaOrdinal,
        ReportCrossTabGrouping Grouping, int Level, int LabelOrdinal);

    private readonly Dictionary<int, (List<CrossTabAxis> Rows, List<CrossTabAxis> Columns)> _crossTabAxes = new();
    private readonly Dictionary<int, List<CrystalCrossTabMeasureBinding>> _crossTabMeasures = new();
    private readonly Dictionary<string, (CrystalDatabaseField Field, int Ordinal)> _crossTabOrder = new(StringComparer.Ordinal);
    private readonly Dictionary<(int Key, Axis Direction, int Level), int> _crossTabNames = new();
    private readonly List<int> _crossTabChartKeys = new();

    internal static (int Scope, int Level, int Length, bool Deferred) ReadGroupNameMetadata(
        CrystalRecordReader record, bool isVersionFourteen) {
        var metadata = record.ReadRecord(0x0071, Schema);
        Require(metadata.Consume([0, 0, 0, 1, 0, 11]), "Group name type");
        int length = metadata.ReadUInt16();
        int scope = record.ReadUInt16();
        Require(length != 0 && metadata.Consume([0, 0, 0, 1, 0, 0]), "Group name metadata");
        int storage = metadata.ReadNarrow();
        int storageWidth = metadata.ReadUInt16();
        bool fixedWidth = storage == 0 && (storageWidth == 2 * length
            || (isVersionFourteen && scope == 0 && length == 255 && storageWidth == 512));
        bool deferredWidth = storage == 1 && length == 255 && storageWidth == 0xfffe;
        Require((fixedWidth || deferredWidth) && metadata.Remaining == 0 && record.Remaining == 6, "Group name metadata");
        int level = record.ReadNarrow();
        Require(record.Matches([0, 0, 0, 1, 0]), "Group name metadata");
        return (scope, level, length, deferredWidth);
    }

    private void ReadGroupName(CrystalRecordReader record, ref bool groupName, bool isVersionFourteen, bool isVersionEleven) {
        int ordinal = _groupNameOrdinal++;
        var (scope, level, length, deferredWidth) = ReadGroupNameMetadata(record, isVersionFourteen);
        if (scope == 0x0300 && (isVersionFourteen || isVersionEleven)) {
            bool monthLabel = isVersionFourteen && !deferredWidth && length == 64;
            Require((deferredWidth || monthLabel) && level < byte.MaxValue, "Detail value grid group name metadata");
            if (monthLabel) _monthGridLabels.Add(ordinal);
            _chartGridNames.Add(ordinal, level + 1);
            return;
        }
        if (scope == 0 && level >= 1 && level < (isVersionFourteen ? MaxTextGroupLevels : 3)) {
            Require(groupName && ordinal == level && level == _nestedNameCount + 1
                && deferredWidth == _deferredReportGroupName, "Nested group name metadata");
            _nestedNameCount++;
            return;
        }
        Require(level is 0 or 1, "Group name metadata");
        if (scope == 0) {
            Require(!groupName && level == 0, "Multiple or unqualified group names");
            groupName = true;
            _deferredReportGroupName = deferredWidth;
            _reportGroupNameLength = length;
            return;
        }

        var direction = (Axis)(scope >> 8);
        int key = scope & 0xff;
        var axis = (key, direction, level);
        Require(key != 0 && direction is Axis.Row or Axis.Column && !_crossTabNames.ContainsKey(axis),
            "Unqualified or duplicate cross-tab axis name");
        _crossTabNames.Add(axis, _crossTabNames.Count);
    }

    private static bool IsCrossTabOrderName(string name) =>
        (name.StartsWith("Row #", StringComparison.Ordinal) || name.StartsWith("Column #", StringComparison.Ordinal))
        && name.EndsWith(" Order", StringComparison.Ordinal);

    private void ReadCrossTabAxes(CrystalRecordReader opening, CrystalRecordReader records, CancellationToken token,
        bool isVersionEleven, bool isVersionFourteen) {
        var header = opening.ReadRecord(CrystalCrossTabRecords.HeaderTag, Schema);
        header.ReadRecord(0x009e, Schema);
        Require(header.Remaining == 53 && header.Consume([0, 1, 0, 1, 0, 0, 0, 0, 0, 0]), "Cross-tab dimensions");
        header.Skip(10); // Design position and size.
        int encodedKey = header.ReadUInt16();
        int key = encodedKey >> 8;
        Require(key != 0 && (encodedKey & 0xff) == 0 && !_crossTabAxes.ContainsKey(key), "Unique cross-tab object key");
        bool grouped = isVersionEleven && CrystalCrossTabRecords.MatchesGroupedHeader(header);
        Require(CrystalCrossTabRecords.MatchesReferences(opening, grouped), "Cross-tab object references");

        var rows = new List<CrossTabAxis>();
        var columns = new List<CrossTabAxis>();
        int emptyGroups = 0;
        bool awaitingAxisEnd = false;
        CrystalCrossTabRecords.ReadBody(records, token, (tag, schema, record) => {
            Require(schema == Schema, "Cross-tab record schema");
            if (awaitingAxisEnd || tag == 0x00e6) {
                Require(awaitingAxisEnd && tag == 0x00e6 && record.Remaining == 0, "Cross-tab axis boundary");
                awaitingAxisEnd = false;
                return;
            }
            if (tag == 0x00e5) {
                var axis = ReadCrossTabAxis(record, key, isVersionEleven, isVersionFourteen, grouped, out Axis direction);
                if (axis is null) {
                    emptyGroups++;
                } else {
                    var axes = direction == Axis.Row ? rows : columns;
                    Require(axis.Level == axes.Count, "Cross-tab axis hierarchy");
                    axes.Add(axis);
                }
                awaitingAxisEnd = true;
                return;
            }

            // Framing and presentation records inside the object do not define report-level execution.
            Require(tag is 0x0008 or 0x00a1 or 0x00a2 or 0x00a7 or 0x00a8 or 0x00be
                or 0x00c0 or 0x00c1 or 0x00c2 or 0x00c3 or 0x00ce or 0x00cf or 0x00d2 or 0x00d3
                or 0x00d7 or 0x00d8 or 0x00db or 0x00dc or 0x00df or 0x00e0 or 0x00ea
                or 0x00eb or 0x00ed or 0x00ef or 0x00f1 or 0x00f3 or 0x00f5 or 0x00f7 or 0x00f9
                or 0x00fb or 0x00fd or 0x0101 or 0x0102 or 0x0143 or 0x0144 or 0x0145 or 0x017e or 0x017f,
                $"Cross-tab definition record {tag:x4}");
        });
        Require(!awaitingAxisEnd, "Cross-tab axis boundary");
        int depth = grouped ? 2 : 1;
        Require(rows.Count == depth && columns.Count == depth && emptyGroups == 2, "Incomplete cross-tab axes");
        if (grouped) {
            Require(columns[0].Field == columns[1].Field && columns[0].Grouping == ReportCrossTabGrouping.CalendarYear
                && columns[1].Grouping == ReportCrossTabGrouping.CalendarQuarter && rows[0].Field != rows[1].Field
                && rows.All(axis => axis.Field.Type == CrystalSavedFieldType.String), "Grouped cross-tab field hierarchy");
        }
        _crossTabAxes.Add(key, (rows, columns));
    }

    internal readonly record struct AxisDeclaration((string Name, int Pool, int Index) Field, int Interval,
        (string Name, int Pool, int Index) Label, (string Name, int Pool, int Index) Order);

    // Empty axes carry the same options as populated ones. Consume and validate
    // the whole block before deciding whether it contributes a grouping level.
    internal static AxisDeclaration? ReadAxisDeclaration(CrystalRecordReader record, bool isVersionEleven, bool isVersionFourteen,
        bool grouped, Func<CrystalRecordReader, (string Name, int Pool, int Index)> readReference,
        Func<CrystalRecordReader, string> readString) {
        var reference = readReference(record);
        int interval = record.ReadNarrow();
        Require((interval == 0 || (isVersionFourteen && interval == 4) || (isVersionEleven && interval == 7) || (grouped && interval == 5))
            && record.ReadUInt16() == 0, "Cross-tab axis order");
        readString(record); // Inactive Top N catch-all label.
        Require(record.ReadUInt16() == 0 && record.ReadUInt16() == 1, "Cross-tab Top N");
        readString(record);
        var label = readReference(record);
        var order = readReference(record);
        bool compact = record.Remaining == 71;
        Require((!compact || isVersionEleven) && (!grouped || compact), "Compact cross-tab axis options");
        ReadGroupOptions(record, 0, compact, readReference);
        if (reference == (string.Empty, 0, 0xffff)) {
            Require(interval == 0 && label == reference && order == reference, "Unbound cross-tab axis");
            return null;
        }
        return new AxisDeclaration(reference, interval, label, order);
    }

    private CrossTabAxis? ReadCrossTabAxis(CrystalRecordReader record, int key, bool isVersionEleven, bool isVersionFourteen,
        bool grouped, out Axis direction) {
        var declaration = ReadAxisDeclaration(record, isVersionEleven, isVersionFourteen, grouped, ReadReference, r => ReadString(r));
        if (declaration is null) {
            direction = default;
            return null;
        }
        var (reference, interval, label, order) = declaration.Value;
        (direction, int level) = label.Name switch {
            "Row #1 Name" => (Axis.Row, 0),
            "Column #1 Name" => (Axis.Column, 0),
            "Row #2 Name" when grouped => (Axis.Row, 1),
            "Column #2 Name" when grouped => (Axis.Column, 1),
            _ => throw Unsupported("Cross-tab axis label")
        };
        Require(label.Pool == 4 && (grouped ? label.Index < 4 : label.Index == (int)direction - 1),
            "Cross-tab axis label");
        int formulaId = (key << 8) | (level + 1);
        string formula = direction + " #" + formulaId.ToString(System.Globalization.CultureInfo.InvariantCulture) + " Order";
        Require(order.Pool == 1 && order.Name == "@" + formula, "Cross-tab axis order reference");
        var field = Resolve(reference);
        var grouping = (interval, direction, level, field.Type) switch {
            (4, Axis.Column, 0, CrystalSavedFieldType.Date) => ReportCrossTabGrouping.CalendarMonth,
            (7, Axis.Column, 0, CrystalSavedFieldType.DateTime) => ReportCrossTabGrouping.CalendarYear,
            (5, Axis.Column, 1, CrystalSavedFieldType.DateTime) => ReportCrossTabGrouping.CalendarQuarter,
            (0, _, _, CrystalSavedFieldType.Int32 or CrystalSavedFieldType.String) => ReportCrossTabGrouping.FieldValue,
            _ => throw Unsupported("Cross-tab axis field type")
        };
        return new CrossTabAxis(field, formula, order.Index, grouping, level, label.Index);
    }

    private IReadOnlyList<CrystalCrossTabBinding> BindCrossTabs() {
        int axesCount = _crossTabAxes.Values.Sum(axes => axes.Rows.Count + axes.Columns.Count);
        Require(_crossTabMeasures.Count == _crossTabAxes.Count && _crossTabNames.Count == axesCount
            && _crossTabOrder.Count == axesCount
            && _crossTabChartKeys.All(key => _crossTabAxes.ContainsKey(key)), "Unmatched cross-tab bindings");
        if (_crossTabAxes.Count == 0) return Array.Empty<CrystalCrossTabBinding>();
        var results = new List<CrystalCrossTabBinding>(_crossTabAxes.Count);
        foreach (var item in _crossTabAxes) {
            int key = item.Key;
            var (rows, columns) = item.Value;
            bool grouped = rows.Count == 2;
            Require(!grouped || (_crossTabAxes.Count == 1 && _group is null && !_crossTabChartKeys.Contains(key)),
                "Grouped cross-tab report scope");
            if (!_crossTabMeasures.TryGetValue(key, out var values)) throw Unsupported("Unmatched cross-tab summary");
            Require(values[0].Operation == ReportCrossTabOperation.Sum && (grouped
                ? values.Count == 2 && values[1].Operation == ReportCrossTabOperation.Average
                    && values[0].Field == values[1].Field && values[0].Field.Type == CrystalSavedFieldType.Currency
                : values.Count == 1), "Cross-tab measure sequence");
            results.Add(new CrystalCrossTabBinding(key, BindAxes(rows, Axis.Row), BindAxes(columns, Axis.Column), values.ToArray()));

            CrystalCrossTabAxisBinding[] BindAxes(List<CrossTabAxis> axes, Axis direction) {
                var bound = new CrystalCrossTabAxisBinding[axes.Count];
                for (int i = 0; i < axes.Count; i++) {
                    var axis = axes[i];
                    Require(_crossTabNames.TryGetValue((key, direction, i), out int directoryIndex)
                        && (!grouped || axis.LabelOrdinal == CrystalCrossTabRecords.GroupedLabel(directoryIndex, axesCount))
                        && _crossTabOrder.TryGetValue(axis.OrderFormula, out var order)
                        && order == (axis.Field, axis.FormulaOrdinal), "Unmatched cross-tab axis binding");
                    bound[i] = new CrystalCrossTabAxisBinding(axis.Field, axis.Grouping);
                }
                return bound;
            }
        }
        return results;
    }
}
