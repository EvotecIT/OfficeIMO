using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Collections.Concurrent;
using System.Data;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Reflection;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal bool TryInsertOwnedDataTableAsDeferredDirectSave(DataTable table, int startRow, bool includeHeaderRow, string range) {
            ArgumentNullException.ThrowIfNull(table);
            if (string.IsNullOrEmpty(range)) {
                return false;
            }

            if (!CanRegisterDirectTabularSaveCandidate(startRow, 1, table.Columns.Count)) {
                return false;
            }

            return _excelDocument.RegisterDeferredDirectTabularSaveCandidate(this, table, includeHeaderRow, range);
        }

        internal bool TryInsertRowsAsDeferredDirectSave(
            string tableNameForModel,
            IReadOnlyList<string> columnNames,
            IReadOnlyList<Type> columnTypes,
            object?[][] rows,
            int startRow,
            bool includeHeaderRow,
            string range) {
            ArgumentNullException.ThrowIfNull(columnNames);
            ArgumentNullException.ThrowIfNull(columnTypes);
            ArgumentNullException.ThrowIfNull(rows);
            if (string.IsNullOrEmpty(range)) {
                return false;
            }

            if (!CanRegisterDirectTabularSaveCandidate(startRow, 1, columnNames.Count)) {
                return false;
            }

            if (HasDuplicateObjectExportHeaders(columnNames)) {
                return false;
            }

            return _excelDocument.RegisterDeferredDirectTabularSaveCandidate(
                this,
                tableNameForModel,
                columnNames,
                columnTypes,
                rows,
                includeHeaderRow,
                range);
        }

        private bool TryInsertCellValuesAsDeferredDirectSave(
            string tableNameForModel,
            IReadOnlyList<string> columnNames,
            IReadOnlyList<Type> columnTypes,
            object?[] values,
            int columnCount,
            int rowCount,
            int startRow,
            bool includeHeaderRow,
            string range,
            bool includeCellReferences = true,
            bool valuesMatchColumnTypes = false) {
            ArgumentNullException.ThrowIfNull(columnNames);
            ArgumentNullException.ThrowIfNull(columnTypes);
            ArgumentNullException.ThrowIfNull(values);
            if (string.IsNullOrEmpty(range)) {
                return false;
            }

            if (!CanRegisterDirectTabularSaveCandidate(startRow, 1, columnNames.Count)) {
                return false;
            }

            if (HasDuplicateObjectExportHeaders(columnNames)) {
                return false;
            }

            return _excelDocument.RegisterDeferredDirectCellValuesSaveCandidate(
                this,
                tableNameForModel,
                columnNames,
                columnTypes,
                values,
                columnCount,
                rowCount,
                valuesMatchColumnTypes,
                includeHeaderRow,
                range,
                includeCellReferences: includeCellReferences,
                preserveMissingValues: true);
        }

        private bool TryInsertCellValuesAsDeferredDirectSave(
            string tableNameForModel,
            IReadOnlyList<string> columnNames,
            IReadOnlyList<Type> columnTypes,
            ExcelTabularCellValues values,
            int startRow,
            bool includeHeaderRow,
            string range) {
            ArgumentNullException.ThrowIfNull(columnNames);
            ArgumentNullException.ThrowIfNull(columnTypes);
            ArgumentNullException.ThrowIfNull(values);
            if (string.IsNullOrEmpty(range)
                || !CanRegisterDirectTabularSaveCandidate(startRow, 1, columnNames.Count)
                || HasDuplicateObjectExportHeaders(columnNames)) {
                return false;
            }

            return _excelDocument.RegisterDeferredDirectCellValuesSaveCandidate(
                this, tableNameForModel, columnNames, columnTypes, values, includeHeaderRow, range);
        }

        private static bool HasDuplicateObjectExportHeaders(IEnumerable<string> columnNames) {
            return HasDuplicateObjectExportHeaders(columnNames, StringComparer.OrdinalIgnoreCase);
        }

        private static bool HasDuplicateObjectExportHeaders(IEnumerable<string> columnNames, StringComparer comparer) {
            var seen = new HashSet<string>(comparer);
            foreach (var columnName in columnNames) {
                if (!seen.Add(columnName ?? string.Empty)) {
                    return true;
                }
            }

            return false;
        }

        private bool CanRegisterDirectTabularSaveCandidate(int startRow, int startColumn, int columnCount) {
            if (startRow != 1 || startColumn != 1 || columnCount <= 0 || !IsOnlyVisibleWorksheetWithoutParts()) {
                return false;
            }

            return ReadWorksheetObject(worksheet => {
                if (!IsNeutralDirectTabularWorksheet(worksheet)) return false;
                foreach (OfficeXmlNode row in worksheet.Child(WorksheetMarkup, "sheetData").Children(WorksheetMarkup, "row")) {
                    if (row.Child(WorksheetMarkup, "c").Exists) return false;
                }
                return true;
            }, includePendingCells: true,
                readGrid: grid => IsNeutralDirectTabularWorksheet(grid.Metadata) && !grid.Rows.Any(RowHasCells));
        }

        private static bool IsNeutralDirectTabularWorksheet(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (child.Is(WorksheetMarkup, "sheetViews") && IsNeutralSheetViews(child)) continue;
                if (!child.Is(WorksheetMarkup, "sheetData")) return false;
            }
            return true;
        }

        private bool IsOnlyVisibleWorksheetWithoutParts(bool prepareWorksheet = false) {
            if (_excelDocument.HasPackagePropertiesDirty) return false;

            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            var sheets = workbook.Root.Child(WorksheetMarkup, "sheets").Children(WorksheetMarkup, "sheet").GetEnumerator();
            if (!sheets.MoveNext()) return false;
            OfficeXmlNode onlySheet = sheets.Current;
            if (sheets.MoveNext() || onlySheet.Attribute("state") is string state && state != "visible") return false;

            ExcelPartRef metadataPart = ExcelPartRef.WorksheetForMetadata(this);
            if (workbook.GetPartById(onlySheet.Attribute(OfficeXmlNamespaces.Relationships, "id")) != metadataPart
                || ReadLayoutUInt32(onlySheet, "sheetId") != ExcelPartRef.SheetId(this)) return false;

            ExcelPartRef part = prepareWorksheet ? ExcelPartRef.Worksheet(this) : metadataPart;
            return !part.Drawings.Exists && !part.FirstPartOfKind(ExcelPartKind.WorksheetComments).Exists
                && !part.HasExternalRelationships && !part.FirstPartOfKind(ExcelPartKind.Table).Exists;
        }

        internal static string BuildObjectExportRange(int startRow, int columnCount, int dataRowCount, bool includeHeaderRow) {
            int rowCount = dataRowCount + (includeHeaderRow ? 1 : 0);
            if (columnCount <= 0 || rowCount <= 0) {
                return string.Empty;
            }

            return ExcelA1.CellReference(startRow, 1) + ":" + ExcelA1.CellReference(startRow + rowCount - 1, columnCount);
        }


        private static object?[][] CreateObjectExportRows(IReadOnlyList<string> headers, IReadOnlyList<Dictionary<string, object?>> rows, out Type[] columnTypes) {
            var values = new object?[rows.Count][];
            var inferredColumnTypes = new Type?[headers.Count];
            for (int r = 0; r < rows.Count; r++) {
                var rowValues = new object?[headers.Count];
                for (int c = 0; c < headers.Count; c++) {
                    object? value = rows[r].TryGetValue(headers[c], out var entry) ? entry : null;
                    rowValues[c] = value;
                    UpdateObjectExportColumnType(inferredColumnTypes, c, value);
                }

                values[r] = rowValues;
            }

            columnTypes = CompleteObjectExportColumnTypes(inferredColumnTypes);
            return values;
        }

        private static void UpdateObjectExportColumnType(Type?[] inferredColumnTypes, int columnIndex, object? value) {
            if (value == null || value == DBNull.Value || inferredColumnTypes[columnIndex] == typeof(object)) {
                return;
            }

            Type valueType = value.GetType();
            UpdateObjectExportColumnType(inferredColumnTypes, columnIndex, valueType);
        }

        private static void UpdateObjectExportColumnType(Type?[] inferredColumnTypes, int columnIndex, Type? valueType) {
            if (valueType == null || inferredColumnTypes[columnIndex] == typeof(object)) {
                return;
            }

            Type? inferred = inferredColumnTypes[columnIndex];
            if (inferred == valueType) {
                return;
            }

            inferredColumnTypes[columnIndex] = inferred == null ? valueType : typeof(object);
        }

        internal static Type[] CompleteObjectExportColumnTypes(Type?[] inferredColumnTypes) {
            var columnTypes = new Type[inferredColumnTypes.Length];
            for (int i = 0; i < columnTypes.Length; i++) {
                columnTypes[i] = inferredColumnTypes[i] ?? typeof(object);
            }

            return columnTypes;
        }
    }
}
