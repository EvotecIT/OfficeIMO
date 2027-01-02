namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private readonly Dictionary<int, CrystalReportObject> _matrices = [];
    private readonly List<(int Key, int Offset, CrystalTotal Total, int Ordinal)> _matrixTotals = [];
    private readonly Dictionary<int, CrystalFormula> _propertyFormulas = [];
    private readonly List<MatrixTemplate> _templates = [];
    private int _summaryCount;

    // A cross-tab's summaries are declared outside its frame. Do not bind by position or by display name.
    private void AttachMeasures() {
        var ordinals = new Dictionary<int, int[]>();
        foreach (var group in _matrixTotals.GroupBy(entry => entry.Key)) {
            token.ThrowIfCancellationRequested();
            if (_matrices.TryGetValue(group.Key, out var matrix)) {
                matrix.Measures = new ReportReadOnlyList<CrystalTotal>(group.Select(entry => entry.Total));
                ordinals.Add(group.Key, group.Select(entry => entry.Ordinal).ToArray());
            } else {
                foreach (var entry in group) Unknown(entry.Offset);
            }
        }

        foreach (var template in _templates) {
            token.ThrowIfCancellationRequested();
            try {
                if (ordinals.TryGetValue(template.Key, out var indices) && ValidateMatrix(template, indices)) continue;
            } catch (Exception error) when (error is NotSupportedException or ReportException or InvalidDataException) {
                Unknown(template.Offset);
            }
            Note("CRYSTAL_CROSSTAB_PARTIAL", At(template.Offset), "Some cross-tab options or bindings are unresolved.");
        }
    }

    private void ReadDataObject(CrystalReportObject item, bool chart, CrystalRecordReader record,
        CrystalRecordReader records, int offset) {
        if (!chart) {
            ReadMatrix(item, record, records, offset);
            return;
        }
        try {
            var header = CrystalChartRecords.ReadObject(record);
            if (header.Remaining > 0) ReadGeometry(item, header.ReadRecord(0x009e, Schema));
        } catch (NotSupportedException) {
            Unknown(offset);
        }

        // Scan to the matching end, including when a local declaration is unsupported.
        var groups = new List<CrystalOrder>();
        var measures = new List<CrystalTotal>();
        bool positioned = false;
        bool formatted = false;
        CrystalChartRecords.Skip(records, token, readChild: ReadChild, map: item.Kind == CrystalObjectKind.Map);
        item.Groups = new ReportReadOnlyList<CrystalOrder>(groups);
        item.Measures = new ReportReadOnlyList<CrystalTotal>(measures);
        Note(item.Kind == CrystalObjectKind.Map ? "CRYSTAL_MAP_PARTIAL" : "CRYSTAL_CHART_PARTIAL", At(offset),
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
                        ReadOrder(child, true, position, groups);
                        break;
                    case 0x007f:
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
