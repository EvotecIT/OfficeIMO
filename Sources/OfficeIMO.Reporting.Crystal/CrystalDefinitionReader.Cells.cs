using Cell = OfficeIMO.Reporting.Crystal.CrystalCrossTabRecords.Cell;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private readonly HashSet<int> _groupedMatrices = [];
    private CrystalSavedFieldType? _cellType;

    // One literal run per label, one font and one set of typed format slots per field.
    // These are ordered child records, including the empty slots and the font terminator.
    private static readonly ushort[] LabelRecords = [
        0x00be, 0x00fd, 0x00ed, 0x00c0, 0x00c2, 0x0101, 0x0008, 0x0102, 0x00c3, 0x00c1
    ];
    private static readonly ushort[] FieldRecords = [
        0x00be, 0x00fd, 0x00ed, 0x0101, 0x0008, 0x0102,
        0x00ea, 0x00f1, 0x00f9, 0x00f9, 0x00ef, 0x00f3, 0x00f7, 0x00f5, 0x00fb, 0x00eb
    ];

    // Keep the cell's paragraph, font and condition state separate from the outer object.
    // The two readers share the same record cursor, character quota, item quota and cancellation.
    private sealed class MatrixTemplate(CrystalReportObject item, int offset) {
        internal readonly CrystalReportObject Item = item;
        internal readonly int Offset = offset;
        internal int Key, LabelWidth, HeadingHeight, X, Y;
        internal bool Grouped;
        internal CrystalRecordReader? Options;
        internal readonly Dictionary<(int Row, int Column), Cell> Positions = [];
        internal CrystalLayoutReader.CrossTabPrototypes Axes = new(1, 1);
        internal bool Valid;
    }

    private void ReadMatrix(CrystalReportObject item, CrystalRecordReader record, CrystalRecordReader records, int offset) {
        var template = new MatrixTemplate(item, offset);
        _templates.Add(template);
        int start = _findings.Count;
        try {
            var header = record.ReadRecord(CrystalCrossTabRecords.HeaderTag, Schema);
            var geometry = header.ReadRecord(0x009e, Schema);
            ReadGeometry(item, geometry);
            if (geometry.Remaining != 0) Unknown(offset);
            if (header.Remaining != 53 || !header.Consume([0, 1, 0, 1, 0, 0, 0, 0, 0, 0])) throw new NotSupportedException();
            template.HeadingHeight = header.ReadUInt16();
            if (header.ReadUInt16() != 0) Unknown(offset);
            template.LabelWidth = header.ReadUInt16();
            template.X = header.ReadUInt16();
            template.Y = header.ReadUInt16();
            int encoded = header.ReadUInt16();
            int key = encoded >> 8;
            if (key == 0 || (encoded & 0xff) != 0 || _matrices.ContainsKey(key)) throw new NotSupportedException();
            _matrices.Add(key, item);
            template.Key = key;
            template.Options = header;
            template.Grouped = _major == 11 && CrystalCrossTabRecords.MatchesGroupedHeader(header.Fork());
            if (template.Grouped) {
                _groupedMatrices.Add(key);
                template.Axes = new(2, 2);
            }
            if (!CrystalCrossTabRecords.MatchesReferences(record, template.Grouped)) Unknown(offset);
        } catch (Exception error) when (error is NotSupportedException or ReportException or InvalidDataException) {
            Unknown(offset);
        }

        var groups = new List<CrystalOrder>();
        var cells = new List<(int? Row, int? Column, CrystalReportObject Content)>();
        var nested = new CrystalDefinitionReader(budget, token, prefix) { _section = _section, _major = _major };
        int next = 0;
        ushort[] expected = [];
        int line = -1, axes = 0, count = 0;
        bool positioned = false, formatted = false, border = false, endGroup = false, options = false;
        int depth = template.Grouped ? 2 : 1;
        Cell? summary = null;
        CrystalCrossTabRecords.ReadBody(records, token, ReadChild);
        if (nested._item is not null) FinishCell(closed: false);
        IncludeFindings(nested._findings);
        _conditionReferences.AddRange(nested._conditionReferences);
        item.Groups = new ReportReadOnlyList<CrystalOrder>(groups);
        item.CrossTabCells = new ReportReadOnlyList<(int?, int?, CrystalReportObject)>(cells);
        item.HasCrossTabAxes = template.Axes.HasNames;
        template.Valid = _findings.Count == start && !template.Axes.HasUnknownOption && positioned && formatted && border && line == 21 && !endGroup
            && axes == 2 + 2 * depth && !summary.HasValue && template.Positions.Count == (depth + 1) * (depth + 1);

        void ReadChild(ushort tag, ushort? schema, CrystalRecordReader child) {
            int position = child.Position;
            if (schema != Schema) {
                Unknown(position);
                return;
            }
            try {
                if (endGroup) {
                    endGroup = false;
                    if (tag == 0x00e6 && child.Remaining == 0) return;
                    Unknown(position);
                }
                if (nested._item is { } content) {
                    if (tag is 0x00a2 or 0x00a8) {
                        FinishCell(child.Remaining == 0 && (content.Kind == CrystalObjectKind.Field ? tag == 0x00a2 : tag == 0x00a8));
                        return;
                    }
                    // Recover a later property when a record is missing. Never consume a
                    // sibling or apply a duplicate property over one already read.
                    int index = Array.IndexOf(expected, tag, next);
                    if (index >= 0) {
                        if (next != index) Unknown(position);
                        next = index + 1;
                        if (!nested.ReadLayout(child, tag, position, records)) Unknown(position);
                        return;
                    }
                    if (Array.IndexOf(expected, tag) >= 0) {
                        Unknown(position);
                        return;
                    }
                    FinishCell(closed: false);
                }

                if (template.Axes.Read(tag, child, r => budget.Text(r))) return;
                switch (tag) {
                    case 0x00be when !positioned:
                        positioned = true;
                        ReadPosition(item, child);
                        return;
                    case 0x00fd when !formatted:
                        formatted = true;
                        ReadFormat(item, child, position);
                        return;
                    case 0x00ed when !border:
                        border = true;
                        if (!ReadFieldStyle(item, child, tag)) Unknown(position);
                        return;
                    case 0x0143 when line == -1 && child.Matches([0, 20]):
                        line = 0;
                        return;
                    case 0x0145 when line is >= 0 and < 20:
                        if (!CrystalCrossTabRecords.MatchesLine(child, line++, calendarColumns: true)) Unknown(position);
                        return;
                    case 0x0144 when line == 20 && child.Remaining == 0:
                        line++;
                        return;
                    case 0x00e5:
                        endGroup = true;
                        axes++;
                        ReadMatrixOrder(child, position, groups, template);
                        return;
                    case 0x00d7 when summary is null:
                        var cell = CrystalCrossTabRecords.ReadCell(child);
                        if (cell.Row > depth || cell.Column > depth || template.Positions.ContainsKey((cell.Row, cell.Column)))
                            throw new NotSupportedException();
                        template.Positions.Add((cell.Row, cell.Column), cell);
                        summary = cell;
                        count = 0;
                        options = false;
                        return;
                    case 0x00db when summary.HasValue && !options:
                        options = CrystalCrossTabRecords.MatchesSummaryOptions(child, (byte)depth);
                        if (!options) Unknown(position);
                        return;
                    case 0x00dc when summary.HasValue:
                        if (!options || count != depth || child.Remaining != 0) Unknown(position);
                        summary = null;
                        return;
                    case 0x00a1 or 0x00a7:
                        if (summary.HasValue && (!options || tag != 0x00a1 || ++count > depth)) Unknown(position);
                        next = 0;
                        expected = tag == 0x00a1 ? FieldRecords : LabelRecords;
                        nested._cellType = !summary.HasValue ? CrystalSavedFieldType.String
                            : template.Grouped ? CrystalSavedFieldType.Currency : CrystalSavedFieldType.Number;
                        ushort inner = tag == 0x00a1 ? (ushort)0x009f : (ushort)0x00a5;
                        nested.StartItem(tag == 0x00a1 ? CrystalObjectKind.Field : CrystalObjectKind.Text, inner, child.ReadRecord(inner, Schema), position, records);
                        if (child.Remaining != 0) Unknown(position);
                        return;
                    case 0x00d8 or 0x00df or 0x00e0 or 0x017f when child.Remaining == 0:
                    case 0x017e when child.Matches([0, 0, 0, 0]):
                        return;
                    default:
                        Unknown(position);
                        return;
                }
            } catch (Exception error) when (error is NotSupportedException or ReportException or InvalidDataException) {
                Unknown(position);
            }
        }

        void FinishCell(bool closed) {
            var cell = nested._item!;
            if (!closed || next != expected.Length || summary.HasValue && cell.NumberFormat is null
                || cell.Kind == CrystalObjectKind.Field && (!nested._fieldFormatEnded || nested._numericFormats != 2)
                || cell.GridSizing is null || cell.LeftTwips is null || cell.TopTwips is null)
                Unknown(nested._objectOffset);
            nested.EndItem();
            nested._objects.Clear();
            nested._unplaced.Clear();
            cells.Add((summary?.Row, summary?.Column, cell));
        }
    }
}
