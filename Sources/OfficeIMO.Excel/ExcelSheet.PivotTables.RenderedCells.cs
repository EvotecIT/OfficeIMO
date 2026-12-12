using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const string PivotTableRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "pivotTable";

        /// <summary>
        /// Names the pivot tables whose location holds no cell values. Excel stores a
        /// pivot's rendered output as ordinary cells; a pivot written without them only
        /// appears after a spreadsheet application refreshes it.
        /// </summary>
        internal IReadOnlyList<string> GetPivotTablesWithoutRenderedCells() {
            // Finding unrendered pivots reads the worksheet's cells, which parses the whole worksheet; a sheet with no
            // pivot table needs none of that.
            MaterializePendingDirectCellValues();
            if (!_excelDocument.ExecuteReadWithoutMaterializing(HasPivotTables)) return Array.Empty<string>();
            return ReadWorksheetObject(worksheet => {
                if (DeferredEntry is { } entry &&
                    _excelDocument.TryReadWorksheetPackage(entry, ReadPivotDefinitions, out List<(string Name, string Location)> definitions)) {
                    return FindUnrenderedPivotTables(definitions, (starts, ends) => ReadPivotOutputCells(worksheet, starts, ends));
                }

                return FindUnrenderedPivotTables(ReadLivePivotLocations(), (starts, ends) => ReadPivotOutputCells(worksheet, starts, ends));
            }, includePendingCells: true, readGrid: grid =>
                FindUnrenderedPivotTables(ReadLivePivotLocations(), (starts, ends) => ReadPivotOutputCells(grid, starts, ends)));
        }

        // Answers from the same source the read below takes: the stored package when the read goes there, otherwise the
        // live worksheet.
        private bool HasPivotTables() {
            List<(string Name, string Location)>? definitions = null;
            bool stored = DeferredEntry is { } entry && _excelDocument.TryReadWorksheetPackage(entry, ReadPivotDefinitions, out definitions);
            if (stored && definitions!.Count > 0) return true;
            if (stored && _excelDocument.ReadsStoredWorksheetObjects) return false;
            return ReadLivePivotLocations().Any();
        }

        private IEnumerable<(string Name, string Location)> ReadLivePivotLocations() =>
            ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Pivot).Select(part => ReadPivotLocation(part.ReadPivotRoot()));

        private static List<(string Name, string Location)> ReadPivotDefinitions(OfficeOpcPackage package, ExcelDeferredSheet sheet) {
            var definitions = new List<(string Name, string Location)>();
            foreach (OfficeOpcRelationship relationship in package.GetRelationships(sheet.PartName)) {
                if (relationship.Type != PivotTableRelationship || relationship.TargetPartName is not string name || !package.PartExists(name)) continue;
                using OfficePooledBytes bytes = package.ReadPart(name);
                OfficeXmlTree tree = OfficeXmlTree.Parse(bytes.Array, bytes.Length, package.Namespaces);
                definitions.Add(ReadPivotLocation(new OfficeXmlNode(tree, tree.Root)));
            }
            return definitions;
        }

        private static (string Name, string Location) ReadPivotLocation(OfficeXmlNode definition) =>
            (definition.Attribute("name") ?? string.Empty, definition.Child(WorksheetMarkup, "location").Attribute("ref") ?? string.Empty);

        private static IReadOnlyList<string> FindUnrenderedPivotTables(IEnumerable<(string Name, string Location)> definitions,
            Func<int[], int[], Dictionary<int, List<int>>> readCells) {
            var unrendered = new List<string>();
            var ranges = new List<(string Name, int FirstRow, int FirstColumn, int LastRow, int LastColumn)>();
            foreach ((string name, string location) in definitions) {
                if (name.Length == 0 || !ExcelA1.TryParseRange(location, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) continue;
                ranges.Add((name, firstRow, firstColumn, lastRow, lastColumn));
            }
            if (ranges.Count == 0) return unrendered;

            var intervals = ranges.OrderBy(range => range.FirstRow).ToArray();
            var firstRows = new int[intervals.Length];
            var lastRows = new int[intervals.Length];
            int greatestLastRow = 0;
            for (int i = 0; i < intervals.Length; i++) {
                firstRows[i] = intervals[i].FirstRow;
                greatestLastRow = Math.Max(greatestLastRow, intervals[i].LastRow);
                lastRows[i] = greatestLastRow;
            }

            Dictionary<int, List<int>> values = readCells(firstRows, lastRows);
            int[] populatedRows = values.Keys.OrderBy(row => row).ToArray();
            foreach ((string name, int firstRow, int firstColumn, int lastRow, int lastColumn) in ranges) {
                int index = Array.BinarySearch(populatedRows, firstRow);
                if (index < 0) index = ~index;
                bool hasValue = false;
                while (index < populatedRows.Length && populatedRows[index] <= lastRow) {
                    List<int> columns = values[populatedRows[index++]];
                    int column = columns.BinarySearch(firstColumn);
                    if (column < 0) column = ~column;
                    if (column >= columns.Count || columns[column] > lastColumn) continue;
                    hasValue = true;
                    break;
                }
                if (!hasValue) unrendered.Add(name);
            }
            return unrendered;
        }

        private static Dictionary<int, List<int>> ReadPivotOutputCells(OfficeXmlNode worksheet, int[] firstRows, int[] lastRows) {
            var cells = new Dictionary<int, List<int>>();
            int rowIndex = 0;
            foreach (OfficeXmlNode row in worksheet.Child(WorksheetMarkup, "sheetData").Children(WorksheetMarkup, "row")) {
                if (row.UInt32Attribute("r") is uint explicitRow && explicitRow > 0) {
                    rowIndex = checked((int)explicitRow);
                } else {
                    int referencedRow = 0;
                    foreach (OfficeXmlNode cell in row.Children(WorksheetMarkup, "c")) {
                        if (ExcelA1.TryParseCellReferenceFast(cell.Attribute("r"), out referencedRow, out _)) break;
                    }
                    rowIndex = referencedRow > 0 ? referencedRow : rowIndex + 1;
                }

                // The last start at or before this row carries the greatest end of all such ranges.
                if (!ContainsPivotRow(rowIndex, firstRows, lastRows)) continue;

                int nextColumn = 1;
                foreach (OfficeXmlNode cell in row.Children(WorksheetMarkup, "c")) {
                    string? reference = cell.Attribute("r");
                    int column = string.IsNullOrEmpty(reference) ? 0 : ExcelA1.ParseColumnIndexFromCellReferenceFast(reference!);
                    if (column <= 0) column = nextColumn;
                    nextColumn = column + 1;
                    if (!cell.Child(WorksheetMarkup, "v").Exists && !cell.Child(WorksheetMarkup, "is").Exists) continue;
                    if (!cells.TryGetValue(rowIndex, out List<int>? columns)) {
                        columns = new List<int>();
                        cells.Add(rowIndex, columns);
                    }
                    columns.Add(column);
                }
            }
            foreach (List<int> columns in cells.Values) columns.Sort();
            return cells;
        }

        private static Dictionary<int, List<int>> ReadPivotOutputCells(ExcelWorksheetGrid grid, int[] firstRows, int[] lastRows) {
            var cells = new Dictionary<int, List<int>>();
            int previousRow = 0;
            foreach (ExcelGridRow row in grid.Rows) {
                int rowIndex = ExcelWorksheetCoordinates.GetRowIndex(row.Markup, ref previousRow);
                if (!ContainsPivotRow(rowIndex, firstRows, lastRows)) continue;

                int nextColumn = 1;
                int nextCompact = 0;
                foreach (ExcelGridCell cell in row.MarkupCells) {
                    AddCompactPivotOutputCells(cells, row, rowIndex, ref nextCompact, row.CompactsBefore(cell), ref nextColumn);
                    int column = ExcelWorksheetCoordinates.GetColumnIndex(cell.Reference, ref nextColumn);
                    if (cell.ValueText != null || cell.InlineString.Exists) AddPivotOutputCell(cells, rowIndex, column);
                }
                AddCompactPivotOutputCells(cells, row, rowIndex, ref nextCompact, row.CompactCount, ref nextColumn);
            }
            foreach (List<int> columns in cells.Values) columns.Sort();
            return cells;
        }

        private static void AddCompactPivotOutputCells(Dictionary<int, List<int>> cells, ExcelGridRow row, int rowIndex,
            ref int nextCompact, int end, ref int nextColumn) {
            while (nextCompact < end) {
                ref ExcelStoredCell cell = ref row.CompactCellAt(nextCompact++);
                nextColumn = cell.Column + 1;
                if (cell.HasValue) AddPivotOutputCell(cells, rowIndex, cell.Column);
            }
        }

        private static void AddPivotOutputCell(Dictionary<int, List<int>> cells, int row, int column) {
            if (!cells.TryGetValue(row, out List<int>? columns)) {
                columns = new List<int>();
                cells.Add(row, columns);
            }
            columns.Add(column);
        }

        private static bool ContainsPivotRow(int row, int[] firstRows, int[] lastRows) {
            int interval = Array.BinarySearch(firstRows, row);
            if (interval >= 0) return true;
            int preceding = ~interval - 1;
            return preceding >= 0 && lastRows[preceding] >= row;
        }
    }
}
