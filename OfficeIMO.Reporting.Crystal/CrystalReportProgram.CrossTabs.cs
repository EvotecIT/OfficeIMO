namespace OfficeIMO.Reporting.Crystal;

internal sealed record CrystalCrossTabBinding(int ObjectKey, CrystalDatabaseField RowField,
    CrystalDatabaseField ColumnField, CrystalDatabaseField ValueField, int SummaryOrdinal);

internal sealed partial class CrystalReportProgram {
    private enum Axis { Row = 1, Column = 2 }

    private sealed record CrossTabAxis(CrystalDatabaseField Field, string OrderFormula, int FormulaOrdinal);

    private readonly Dictionary<int, (CrossTabAxis Row, CrossTabAxis Column)> _crossTabAxes = new();
    private readonly Dictionary<int, (CrystalDatabaseField Field, int Ordinal)> _crossTabMeasures = new();
    private readonly Dictionary<string, (CrystalDatabaseField Field, int Ordinal)> _crossTabOrder = new(StringComparer.Ordinal);
    private readonly HashSet<(int Key, Axis Direction)> _crossTabNames = new();
    private readonly List<int> _crossTabChartKeys = new();

    private void ReadGroupName(CrystalRecordReader record, ref bool groupName) {
        var metadata = record.ReadRecord(0x0071, Schema);
        Require(metadata.Consume([0, 0, 0, 1, 0, 11]), "Group name type");
        int length = metadata.ReadUInt16();
        int scope = record.ReadUInt16();
        Require(length != 0 && metadata.Consume([0, 0, 0, 1, 0, 0]), "Group name metadata");
        int storage = metadata.ReadNarrow();
        int storageWidth = metadata.ReadUInt16();
        bool fixedWidth = storage == 0 && storageWidth == 2 * length;
        bool deferredWidth = scope != 0 && storage == 1 && length == 255 && storageWidth == 0xfffe;
        Require((fixedWidth || deferredWidth) && metadata.Remaining == 0
            && record.Matches([0, 0, 0, 0, 1, 0]), "Group name metadata");
        if (scope == 0) {
            Require(!groupName, "Multiple group names");
            groupName = true;
            return;
        }

        var direction = (Axis)(scope >> 8);
        int key = scope & 0xff;
        Require(key != 0 && direction is Axis.Row or Axis.Column && _crossTabNames.Add((key, direction)),
            "Unqualified or duplicate cross-tab axis name");
    }

    private static bool IsCrossTabOrderName(string name) =>
        (name.StartsWith("Row #", StringComparison.Ordinal) || name.StartsWith("Column #", StringComparison.Ordinal))
        && name.EndsWith(" Order", StringComparison.Ordinal);

    private void ReadCrossTabAxes(CrystalRecordReader opening, CrystalRecordReader records, CancellationToken token) {
        var header = opening.ReadRecord(CrystalCrossTabRecords.HeaderTag, Schema);
        header.ReadRecord(0x009e, Schema);
        Require(header.Remaining == 53 && header.Consume([0, 1, 0, 1, 0, 0, 0, 0, 0, 0]), "Cross-tab dimensions");
        header.Skip(10); // Design position and size.
        int encodedKey = header.ReadUInt16();
        int key = encodedKey >> 8;
        Require(key != 0 && (encodedKey & 0xff) == 0 && !_crossTabAxes.ContainsKey(key), "Unique cross-tab object key");
        Require(opening.Matches([0, 0, 0, 0, 255, 255, 255, 255, 255, 255, 255, 255,
            0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0]), "Cross-tab object references");

        CrossTabAxis? row = null;
        CrossTabAxis? column = null;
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
                var axis = ReadCrossTabAxis(record, key, out Axis direction);
                if (axis is null) {
                    emptyGroups++;
                } else if (direction == Axis.Row) {
                    Require(row is null, "Multiple cross-tab row axes");
                    row = axis;
                } else {
                    Require(column is null, "Multiple cross-tab column axes");
                    column = axis;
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
        if (row is null || column is null || emptyGroups != 2) throw Unsupported("Incomplete cross-tab axes");
        _crossTabAxes.Add(key, (row, column));
    }

    private CrossTabAxis? ReadCrossTabAxis(CrystalRecordReader record, int key, out Axis direction) {
        var reference = ReadReference(record);
        Require(record.Consume([0, 0, 0]), "Cross-tab axis order");
        ReadString(record); // Inactive Top N catch-all label.
        Require(record.ReadUInt16() == 0 && record.ReadUInt16() == 1, "Cross-tab Top N");
        ReadString(record);
        var label = ReadReference(record);
        var order = ReadReference(record);
        ReadGroupOptions(record);
        if (reference == (string.Empty, 0, 0xffff)) {
            Require(label == reference && order == reference, "Unbound cross-tab axis");
            direction = default;
            return null;
        }

        direction = label.Name == "Row #1 Name" ? Axis.Row : Axis.Column;
        Require(label.Pool == 4 && (direction == Axis.Row ? label.Index == 0 : label is ("Column #1 Name", 4, 1)),
            "Cross-tab axis label");
        int formulaId = (key << 8) | 1;
        string formula = direction + " #" + formulaId.ToString(System.Globalization.CultureInfo.InvariantCulture) + " Order";
        Require(order.Pool == 1 && order.Name == "@" + formula, "Cross-tab axis order reference");
        var field = Resolve(reference);
        Require(field.Type is CrystalSavedFieldType.Int32 or CrystalSavedFieldType.String, "Cross-tab axis field type");
        return new CrossTabAxis(field, formula, order.Index);
    }

    private void ReadCrossTabChart(CrystalRecordReader opening, CrystalRecordReader records) {
        var header = opening.ReadRecord(0x00b3, Schema);
        header.ReadRecord(0x00ae, Schema);
        Require(header.Remaining == 0 && opening.Remaining == 4, "Chart object framing");
        records.ReadRecord(0x00be, Schema);
        records.ReadRecord(0x00fd, Schema);
        records.ReadRecord(0x00ed, Schema);
        records.ReadRecord(0x0009, Schema);
        Require(records.ReadRecord(0x0128, Schema).Remaining == 0
            && records.ReadRecord(0x011c, Schema).Matches([0, 0, 2, 0, 1]), "Cross-tab chart profile");
        var source = records.ReadRecord(0x0122, Schema);
        int id = source.ReadUInt16();
        Require((id >> 8) != 0 && (id & 0xff) == 1 && source.Matches([0, 0, 0, 0, 0, 1]),
            "Cross-tab chart source");
        Require(records.ReadRecord(0x0123, Schema).Remaining == 0
            && records.ReadRecord(0x011d, Schema).Remaining == 0, "Cross-tab chart records");
        records.ReadRecord(0x0121, Schema); // Authored chart presentation.
        Require(records.ReadRecord(0x0129, Schema).Remaining == 0
            && records.ReadRecord(0x00b5, Schema).Remaining == 0, "Cross-tab chart boundary");
        _crossTabChartKeys.Add(id >> 8);
    }

    private IReadOnlyList<CrystalCrossTabBinding> BindCrossTabs() {
        Require(_crossTabMeasures.Count == _crossTabAxes.Count && _crossTabNames.Count == 2 * _crossTabAxes.Count
            && _crossTabOrder.Count == 2 * _crossTabAxes.Count
            && _crossTabChartKeys.All(key => _crossTabAxes.ContainsKey(key)), "Unmatched cross-tab bindings");
        if (_crossTabAxes.Count == 0) return Array.Empty<CrystalCrossTabBinding>();
        var results = new List<CrystalCrossTabBinding>(_crossTabAxes.Count);
        foreach (var item in _crossTabAxes) {
            int key = item.Key;
            var (row, column) = item.Value;
            Require(_crossTabNames.Contains((key, Axis.Row)) && _crossTabNames.Contains((key, Axis.Column))
                && _crossTabOrder.TryGetValue(row.OrderFormula, out var rowOrder) && rowOrder == (row.Field, row.FormulaOrdinal)
                && _crossTabOrder.TryGetValue(column.OrderFormula, out var columnOrder)
                && columnOrder == (column.Field, column.FormulaOrdinal), "Unmatched cross-tab axis binding");
            if (!_crossTabMeasures.TryGetValue(key, out var value)) throw Unsupported("Unmatched cross-tab summary");
            results.Add(new CrystalCrossTabBinding(key, row.Field, column.Field, value.Field, value.Ordinal));
        }
        return results;
    }
}
