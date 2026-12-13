namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private readonly List<ChartGridSource> _mapAxes = new();
    private (string Name, int Ordinal)? _mapCurrencyFormula;

    // XI stores the map's group and measure records inside the band. They belong
    // to the map and must never sort, filter or aggregate the report's own rows.
    private void ReadMapGrid(CrystalRecordReader opening, CrystalRecordReader records) {
        Require(_mapAxes.Count == 0, "Multiple map grids");
        var map = CrystalChartRecords.ReadObject(opening);
        Require(map.ReadRecord(0x009e, Schema).Remaining > 0, "Map geometry");
        Require(records.ReadRecord(0x00be, Schema).Remaining == 4 && records.ReadRecord(0x00fd, Schema).Remaining > 0
            && records.ReadRecord(0x00ed, Schema).Remaining > 0 && records.ReadRecord(0x0009, Schema).Remaining == 32
            && records.ReadRecord(0x0119, Schema).Remaining > 0, "Map presentation records");
        var source = records.ReadRecord(0x011c, Schema);
        Require(source.Remaining == 5 && source.Consume([0, 0, 0]), "Map source");
        int dimensions = source.ReadUInt16() switch {
            3 => 1,
            1 => 2,
            _ => throw Unsupported("Map source options")
        };
        Require(records.ReadRecord(0x0126, Schema).Matches([0, 0, 0, 1, 0, 0, 0, (byte)dimensions,
            0, 0, 0, 1, 0, 1, .. new byte[8], 0, 1, 0, 0, 255, 255]), "Map grid directory");
        var (operation, reference, percentage, kind, level, metadata) = ReadSummaryRecord(records.ReadRecord(0x007f, Schema));
        Require(operation == 0 && kind == 2 && level == 0 && !percentage, "Map grid summary scope");
        ReadSummaryType(metadata, CrystalSavedFieldType.Currency, 8);
        if (reference.Pool == 1) _mapCurrencyFormula = (reference.Name, reference.Index);
        else Require(Resolve(reference).Type == CrystalSavedFieldType.Currency, "Map grid summary type");

        for (int i = 0; i < dimensions; i++) {
            var group = records.ReadRecord(0x00e5, Schema);
            var key = ReadReference(group);
            Require(Resolve(key).Type == CrystalSavedFieldType.String && group.Consume([0, 0, 0]), "Map grid text group");
            ReadString(group);
            Require(group.ReadUInt16() == 0 && group.ReadUInt16() == 1, "Map grid Top N");
            ReadString(group);
            var label = ReadReference(group);
            var order = ReadReference(group);
            Require(label.Pool == 4 && order.Pool == 1, "Map grid group references");
            ReadGroupOptions(group, compactAxis: true);
            Empty(0x00e6);
            _mapAxes.Add(new ChartGridSource(key, label, order, [reference]));
        }
        for (int i = 0; i < 2; i++) {
            Require(records.ReadRecord(0x013f, Schema).Matches([0, 0]), "Map grid options");
            Empty(0x0140);
        }
        Empty(0x0127);
        Empty(0x011d);
        Require(records.ReadRecord(0x011b, Schema).Remaining > 0, "Map presentation");
        Require(dimensions == 1 ? records.ReadRecord(0x012a, Schema).Remaining == 14
            : records.ReadRecord(0x012d, Schema).Matches([0, 1, 0, 1]), "Map presentation options");
        Empty(0x011a);
        Empty(0x00b7);

        void Empty(ushort tag) => Require(records.ReadRecord(tag, Schema).Remaining == 0, "Map grid boundary");
    }
}
