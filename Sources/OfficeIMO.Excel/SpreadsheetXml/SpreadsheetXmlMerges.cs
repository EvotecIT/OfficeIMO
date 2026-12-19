using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

internal static class SpreadsheetXmlMerges {
    private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

    internal sealed class ExportRow {
        internal ExportRow(int index, OfficeXmlNode element = default) {
            Index = index;
            Element = element;
        }

        internal int Index { get; }
        internal OfficeXmlNode Element { get; }
        internal SortedList<int, OfficeXmlNode> Cells { get; } = new();
    }

    /// <summary>Materializes sparse merge and annotation anchors without modifying source worksheet cells.</summary>
    internal static Dictionary<string, (int across, int down)> Build(OfficeXmlNode worksheet,
        IEnumerable<string> annotations, SpreadsheetXmlContext context, out IReadOnlyList<ExportRow> result) {
        var annotationSet = new HashSet<string>(annotations, StringComparer.OrdinalIgnoreCase);
        var rows = ReadRows(worksheet, context);
        var merges = new List<(int row, int column, int endRow, int endColumn)>();
        var map = new Dictionary<string, (int across, int down)>(StringComparer.OrdinalIgnoreCase);
        foreach (OfficeXmlNode merge in worksheet.Child(Spreadsheet, "mergeCells").Children(Spreadsheet, "mergeCell")) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            if (merges.Count >= context.Options.MaxCells) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxCells", context.Options.MaxCells, message: "Too many XML Spreadsheet merges.");
            if (!ExcelA1.TryParseRange(merge.Attribute("ref") ?? "", out int row, out int column, out int endRow, out int endColumn))
                throw new InvalidDataException("Invalid merged-cell reference.");
            Coordinate(row, column);
            Coordinate(endRow, endColumn);
            if (endRow < row || endColumn < column) throw new InvalidDataException("Invalid merged-cell order.");
            string reference = ExcelA1.CellReference(row, column);
            if (map.ContainsKey(reference)) throw new InvalidDataException("Duplicate merge anchor.");
            map.Add(reference, (endColumn - column, endRow - row));
            merges.Add((row, column, endRow, endColumn));
            Anchor(row, column);
        }

        foreach (string reference in annotationSet) {
            if (!ExcelReference.TryParse(reference, out var address) || address?.Kind != ExcelReferenceKind.Cell)
                throw new InvalidDataException("Invalid annotation address.");
            Coordinate(address.Start.Row, address.Start.Column);
            Anchor(address.Start.Row, address.Start.Column);
        }

        var ordered = merges.OrderBy(item => item.row).ThenBy(item => item.column).ToArray();
        var active = new (int row, int column, int endRow)[257];
        int mergeIndex = 0;
        foreach (ExportRow row in rows.Values) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            while (mergeIndex < ordered.Length && ordered[mergeIndex].row <= row.Index) {
                var merge = ordered[mergeIndex++];
                for (int column = merge.column; column <= merge.endColumn; column++) {
                    if (active[column].endRow >= merge.row) throw new InvalidDataException("Overlapping merged-cell ranges.");
                    active[column] = (merge.row, merge.column, merge.endRow);
                }
            }

            for (int index = row.Cells.Count - 1; index >= 0; index--) {
                int column = row.Cells.Keys[index];
                var merge = active[column];
                if (merge.endRow < row.Index || merge.row == row.Index && merge.column == column) continue;
                OfficeXmlNode cell = row.Cells.Values[index];
                if (cell.Child(Spreadsheet, "f").Exists || cell.Child(Spreadsheet, "v").Exists
                    || cell.Child(Spreadsheet, "is").Exists || annotationSet.Contains(ExcelA1.CellReference(row.Index, column)))
                    throw new InvalidDataException("XML Spreadsheet cannot preserve data or annotations in covered merged cells.");
                if ((cell.UInt32Attribute("s") ?? 0) != 0) context.Omitted("covered merged-cell formatting");
                row.Cells.RemoveAt(index);
            }
        }

        result = rows.Values.ToArray();
        return map;

        void Anchor(int row, int column) {
            if (!rows.TryGetValue(row, out ExportRow? target)) rows.Add(row, target = new ExportRow(row));
            if (target.Cells.ContainsKey(column)) return;
            context.Cell();
            target.Cells.Add(column, default);
        }
    }

    private static SortedDictionary<int, ExportRow> ReadRows(OfficeXmlNode worksheet, SpreadsheetXmlContext context) {
        var rows = new SortedDictionary<int, ExportRow>();
        int previousRow = 0;
        foreach (OfficeXmlNode source in worksheet.Child(Spreadsheet, "sheetData").Children(Spreadsheet, "row")) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            int index = previousRow + 1;
            if (source.Attribute("r") != null) {
                uint? declared = source.UInt32Attribute("r");
                if (declared == null || declared > int.MaxValue) throw new InvalidDataException("Worksheet row index is invalid.");
                index = (int)declared.Value;
            }
            Coordinate(index, 1);
            if (index <= previousRow) throw new InvalidDataException("Worksheet row indexes must increase.");
            previousRow = index;
            var row = new ExportRow(index, source);
            int column = 0;
            foreach (OfficeXmlNode cell in source.Children(Spreadsheet, "c")) {
                context.Cell();
                int next = column + 1;
                if (cell.Attribute("r") is { } address) {
                    ExcelReference reference = ExcelReference.Parse(address);
                    if (reference.Kind != ExcelReferenceKind.Cell || reference.Start.Row != index)
                        throw new InvalidDataException("Cell address disagrees with its row.");
                    next = reference.Start.Column;
                }
                if (next <= column) throw new InvalidDataException("Worksheet cell indexes must increase.");
                Coordinate(index, next);
                column = next;
                row.Cells.Add(column, cell);
            }
            rows.Add(index, row);
        }
        return rows;
    }
}
