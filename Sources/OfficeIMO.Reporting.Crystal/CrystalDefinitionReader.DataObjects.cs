namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private readonly Dictionary<int, CrystalReportObject> _matrices = [];
    private readonly List<(int Key, int Offset, CrystalTotal Total)> _matrixTotals = [];

    // A cross-tab's summaries are declared outside its frame. Do not bind by position or by display name.
    private void AttachMeasures() {
        foreach (var group in _matrixTotals.GroupBy(entry => entry.Key)) {
            token.ThrowIfCancellationRequested();
            if (_matrices.TryGetValue(group.Key, out var matrix)) {
                matrix.Measures = new ReportReadOnlyList<CrystalTotal>(group.Select(entry => entry.Total));
            } else {
                foreach (var entry in group) Unknown(entry.Offset);
            }
        }
    }

    private void ReadDataObject(CrystalReportObject item, bool chart, CrystalRecordReader record,
        CrystalRecordReader records, int offset) {
        int? matrixKey = chart ? null : 0;
        try {
            var header = chart ? CrystalChartRecords.ReadObject(record) : record.ReadRecord(CrystalCrossTabRecords.HeaderTag, Schema);
            if (header.Remaining > 0) ReadGeometry(item, header.ReadRecord(0x009e, Schema));
            else if (!chart) throw new NotSupportedException();
            if (!chart) {
                if (header.Remaining != 53 || !header.Consume([0, 1, 0, 1, 0, 0, 0, 0, 0, 0])) throw new NotSupportedException();
                header.Skip(10);
                int encoded = header.ReadUInt16();
                int key = encoded >> 8;
                if (key == 0 || (encoded & 0xff) != 0 || _matrices.ContainsKey(key)) throw new NotSupportedException();
                _matrices.Add(key, item);
                matrixKey = key;
            }
        } catch (NotSupportedException) {
            Unknown(offset);
        }

        // Scan to the matching end, including when a local declaration is unsupported.
        var groups = new List<CrystalOrder>();
        var measures = new List<CrystalTotal>();
        bool positioned = false;
        bool formatted = false;
        if (chart) CrystalChartRecords.Skip(records, token, readChild: ReadChild, map: item.Kind == "Map");
        else CrystalCrossTabRecords.ReadBody(records, token, ReadChild);
        item.Groups = new ReportReadOnlyList<CrystalOrder>(groups);
        if (chart) item.Measures = new ReportReadOnlyList<CrystalTotal>(measures);
        Note(item.Kind == "Map" ? "CRYSTAL_MAP_PARTIAL" : chart ? "CRYSTAL_CHART_PARTIAL" : "CRYSTAL_CROSSTAB_PARTIAL", At(offset),
            "The object's presentation or data binding is not fully interpreted.");

        void ReadChild(ushort tag, ushort? schema, CrystalRecordReader child) {
            int position = child.Position;
            if (schema != Schema) {
                Unknown(position);
                return;
            }
            try {
                switch (tag) {
                    case 0x00be when !positioned:
                        positioned = true;
                        if (child.Remaining > 0) ReadPosition(item, child);
                        break;
                    case 0x00fd when !formatted:
                        formatted = true;
                        if (child.Remaining >= 6) ReadFormat(item, child, position);
                        else if (child.Remaining != 0) Unknown(position);
                        break;
                    case 0x00e5:
                        ReadOrder(child, true, position, groups, matrixKey);
                        break;
                    case 0x007f when chart:
                        budget.Claim();
                        measures.Add(CrystalReportProgram.ReadSourceTotal(child, false, budget.Limits, ref budget.Characters,
                            _major, out _, out bool understood, chart: true));
                        if (!understood) Unknown(position);
                        break;
                }
            } catch (Exception error) when (error is NotSupportedException or ReportException) {
                Unknown(position);
            }
        }
    }
}
