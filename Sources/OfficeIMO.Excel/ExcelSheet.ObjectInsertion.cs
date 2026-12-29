using System.Collections.Concurrent;
using System.Data;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Reflection;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int BufferedPowerShellObjectExportInitialColumnCapacity = 16;
        private const int BufferedPowerShellObjectExportColumnLimit = 64;
        private const int ObjectExportMaximumGraphDepth = 64;
        private const int ObjectExportMaximumCollectionItems = 32_768;
        private const int ObjectExportMaximumMaterializedCells = 4_194_304;
        private static readonly ConcurrentDictionary<Type, SimpleObjectExportPlan> SimpleObjectExportPlans = new();
        private static readonly ConcurrentDictionary<Type, PowerShellObjectExportPlan> PowerShellObjectExportPlans = new();

        /// <summary>
        /// Inserts objects into the worksheet by flattening their properties into columns.
        /// Null and DBNull values remain blank cells; an empty string remains text.
        /// </summary>
        /// <typeparam name="T">Type of objects being inserted.</typeparam>
        /// <param name="items">Collection of objects to insert.</param>
        /// <param name="includeHeaderRow">Whether to include column headers.</param>
        /// <param name="startRow">1-based starting row.</param>
        [RequiresUnreferencedCode("Uses reflection over arbitrary object graphs. For AOT-safe usage, map values explicitly with CellValues or pre-flatten using known types.")]
        internal void InsertObjects<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> items, bool includeHeaderRow = true, int startRow = 1) {
            ArgumentNullException.ThrowIfNull(items);

            IReadOnlyList<T> rows = MaterializeObjectRowsBounded(items, includeHeaderRow, startRow);
            if (rows.Count == 0) {
                return;
            }

            if (TryInsertSimpleObjectRowsAsDeferredDirectSave(rows, includeHeaderRow, startRow)) {
                return;
            }

            if (TryInsertSimpleObjectRowsAsCellValues(rows, includeHeaderRow, startRow)) {
                return;
            }

            if (TryInsertFlatDictionaryRowsAsDeferredDirectSave(rows, includeHeaderRow, startRow)) {
                return;
            }

            var flattenedItems = new List<Dictionary<string, object?>>(rows.Count);
            List<string> headers = new List<string>();
            HashSet<string> headerSet = new HashSet<string>();

            foreach (var item in rows) {
                var dict = new Dictionary<string, object?>();
                FlattenObject(item, null, dict);
                flattenedItems.Add(dict);
                foreach (var key in dict.Keys) {
                    if (headerSet.Add(key)) {
                        ValidateObjectExportDenseDimensions(rows.Count, headers.Count + 1, includeHeaderRow);
                        EnsureObjectExportColumnAvailable(headers.Count);
                        headers.Add(key);
                    }
                }
            }

            ValidateObjectExportDenseDimensions(rows.Count, headers.Count, includeHeaderRow);

            string? directSaveRange = null;
            bool hasBlankDisplayHeader = includeHeaderRow && headers.Any(string.IsNullOrWhiteSpace);
            if (!hasBlankDisplayHeader && CanRegisterDirectTabularSaveCandidate(startRow, 1, headers.Count)) {
                try {
                    directSaveRange = BuildObjectExportRange(startRow, headers.Count, flattenedItems.Count, includeHeaderRow);
                    var directRows = CreateObjectExportRows(headers, flattenedItems, out var columnTypes);
                    if (TryInsertRowsAsDeferredDirectSave(Name, headers, columnTypes, directRows, startRow, includeHeaderRow, directSaveRange)) {
                        return;
                    }
                } catch {
                    // Direct-save registration is opportunistic; fall back to the normal cell path.
                }
            }

            int headerRows = includeHeaderRow ? 1 : 0;
            int totalCellCount = checked((rows.Count + headerRows) * Math.Max(1, headers.Count));
            var cells = new (int Row, int Column, object Value)[totalCellCount];
            int cellIndex = 0;
            int row = startRow;
            if (includeHeaderRow) {
                for (int c = 0; c < headers.Count; c++) {
                    cells[cellIndex++] = (row, c + 1, headers[c]);
                }
                row++;
            }

            var columnTypes = new Type?[headers.Count];
            foreach (var dict in flattenedItems) {
                for (int c = 0; c < headers.Count; c++) {
                    object? value = dict.TryGetValue(headers[c], out var entry) ? entry : null;
                    cells[cellIndex++] = (row, c + 1, value!);
                    UpdateObjectExportColumnType(columnTypes, c, value);
                }
                row++;
            }

            // Use the batch CellValues path with planner + execution policy
            CellValuesCore(cells, hasBlankDisplayHeader ? ExcelExecutionMode.Parallel : null, CancellationToken.None, preserveMissingValues: true);
            WidenDateColumns(1, headers.Count, index => columnTypes[index], cellValueFormats: true);
        }

        /// <summary>
        /// Inserts objects into the worksheet using explicit column selectors (AOT-safe).
        /// Null and DBNull selector results remain blank cells; an empty string remains text.
        /// </summary>
        /// <typeparam name="T">Type of objects being inserted.</typeparam>
        /// <param name="items">Collection of objects to insert.</param>
        /// <param name="columns">Column headers and selectors.</param>
        internal void InsertObjects<T>(IEnumerable<T> items, params (string Header, Func<T, object?> Selector)[] columns) {
            InsertObjects(items, includeHeaderRow: true, startRow: 1, columns);
        }

        /// <summary>
        /// Inserts objects into the worksheet using explicit column selectors (AOT-safe).
        /// Null and DBNull selector results remain blank cells; an empty string remains text.
        /// </summary>
        /// <typeparam name="T">Type of objects being inserted.</typeparam>
        /// <param name="items">Collection of objects to insert.</param>
        /// <param name="includeHeaderRow">Whether to include column headers.</param>
        /// <param name="startRow">1-based starting row.</param>
        /// <param name="columns">Column headers and selectors.</param>
        internal void InsertObjects<T>(IEnumerable<T> items, bool includeHeaderRow, int startRow, params (string Header, Func<T, object?> Selector)[] columns) {
            ArgumentNullException.ThrowIfNull(items);
            if (columns == null || columns.Length == 0) {
                throw new ArgumentException("At least one column selector is required.", nameof(columns));
            }

            ValidateObjectExportDenseDimensions(rowCount: 0, columns.Length, includeHeaderRow: false);

            IReadOnlyList<T> rows = MaterializeObjectRowsBounded(items, includeHeaderRow, startRow);
            if (rows.Count == 0) {
                return;
            }

            ValidateObjectExportDenseDimensions(rows.Count, columns.Length, includeHeaderRow);

            var headers = new string[columns.Length];
            var selectors = new Func<T, object?>[columns.Length];
            bool hasBlankDisplayHeader = false;
            for (int c = 0; c < columns.Length; c++) {
                string header = columns[c].Header ?? $"Column{c + 1}";
                headers[c] = header;
                selectors[c] = columns[c].Selector ?? NullObjectSelector;
                if (includeHeaderRow && string.IsNullOrWhiteSpace(header)) {
                    hasBlankDisplayHeader = true;
                }
            }

            // Selectors run once; their results stay typed for every route below.
            ExcelTabularCellValues values = CreateExplicitObjectExportCellValues(rows, selectors, out Type?[] inferredColumnTypes);
            WriteProjectedObjectValues(headers, values, inferredColumnTypes, includeHeaderRow, startRow, hasBlankDisplayHeader);
        }

        /// <summary>
        /// Writes projected selector values: as the workbook's direct model on its only sheet, into the pending cell
        /// buffer on another empty sheet, and through the cell writer otherwise.
        /// </summary>
        private void WriteProjectedObjectValues(string[] headers, ExcelTabularCellValues values, Type?[] inferredColumnTypes,
            bool includeHeaderRow, int startRow, bool hasBlankDisplayHeader) {
            int rowCount = values.RowCount;
            if (!hasBlankDisplayHeader
                && !HasDuplicateObjectExportHeaders(headers)
                && CanRegisterDirectTabularSaveCandidate(startRow, 1, headers.Length)) {
                try {
                    var columnTypes = CompleteObjectExportColumnTypes(inferredColumnTypes);
                    string directSaveRange = BuildObjectExportRange(startRow, headers.Length, rowCount, includeHeaderRow);
                    if (TryInsertCellValuesAsDeferredDirectSave(Name, headers, columnTypes, values, startRow, includeHeaderRow, directSaveRange)) {
                        return;
                    }
                } catch {
                    // Direct-save registration is opportunistic; fall back to the normal cell path.
                }
            }

            if (!hasBlankDisplayHeader
                && TryBufferFreshSheetTabularValues(includeHeaderRow ? headers : null, values, startRow, CancellationToken.None)) {
                WidenDateColumns(1, headers.Length, index => inferredColumnTypes[index]);
                return;
            }

            int headerRows = includeHeaderRow ? 1 : 0;
            int totalCellCount = checked((rowCount + headerRows) * headers.Length);
            var cells = new (int Row, int Column, object Value)[totalCellCount];
            int cellIndex = 0;
            int row = startRow;
            if (includeHeaderRow) {
                for (int c = 0; c < headers.Length; c++) {
                    cells[cellIndex++] = (row, c + 1, headers[c]);
                }
                row++;
            }

            for (int r = 0; r < rowCount; r++) {
                int rowOffset = r * headers.Length;
                for (int c = 0; c < headers.Length; c++) {
                    cells[cellIndex++] = (row, c + 1, values.GetValue(rowOffset + c)!);
                }

                row++;
            }

            CellValuesCore(cells, hasBlankDisplayHeader ? ExcelExecutionMode.Parallel : null, CancellationToken.None, preserveMissingValues: true);
            WidenDateColumns(1, headers.Length, index => inferredColumnTypes[index], cellValueFormats: true);
        }

        private static IReadOnlyList<T> MaterializeObjectRowsBounded<T>(IEnumerable<T> items, bool includeHeaderRow, int startRow, CancellationToken cancellationToken = default, int rowLimit = int.MaxValue) {
            cancellationToken.ThrowIfCancellationRequested();
            if (startRow < 1 || startRow > ExcelA1.MaxRows) {
                throw new ArgumentOutOfRangeException(nameof(startRow), $"Start row must be between 1 and {ExcelA1.MaxRows}.");
            }

            int worksheetLimit = ExcelA1.MaxRows - startRow + 1 - (includeHeaderRow ? 1 : 0);
            int maximumRows = Math.Min(rowLimit, worksheetLimit);
            Exception LimitExceeded() => rowLimit < worksheetLimit
                ? new OfficeLimitExceededException(OfficeLimitOwners.Office, nameof(ObjectFlattenerOptions.MaxRows), maximumRows,
                    message: $"Object insertion exceeds the {maximumRows}-row materialization limit.")
                : new InvalidDataException($"Object insertion exceeds the {maximumRows}-row worksheet limit.");
            if (items is IReadOnlyList<T> readOnlyList) {
                int capturedCount = readOnlyList.Count;
                if (capturedCount > maximumRows) {
                    throw LimitExceeded();
                }

                return capturedCount == 0
                    ? Array.Empty<T>()
                    : new FixedCountReadOnlyList<T>(readOnlyList, capturedCount);
            }

            int capacity = items is IReadOnlyCollection<T> collection ? collection.Count : 0;
            if (capacity > maximumRows) {
                throw LimitExceeded();
            }

            var rows = new ObjectExportRowSnapshot<T>(capacity, maximumRows);
            using var enumerator = items.GetEnumerator();
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                bool hasNext = enumerator.MoveNext();
                cancellationToken.ThrowIfCancellationRequested();
                if (!hasNext) break;
                if (rows.Count >= maximumRows) {
                    throw LimitExceeded();
                }
                rows.Add(enumerator.Current);
            }
            return rows;
        }

        private sealed class FixedCountReadOnlyList<T> : IReadOnlyList<T> {
            private readonly IReadOnlyList<T> _source;

            internal FixedCountReadOnlyList(IReadOnlyList<T> source, int count) {
                _source = source;
                Count = count;
            }

            public int Count { get; }

            public T this[int index] {
                get {
                    if ((uint)index >= (uint)Count) {
                        throw new ArgumentOutOfRangeException(nameof(index));
                    }

                    return _source[index];
                }
            }

            public IEnumerator<T> GetEnumerator() {
                for (int index = 0; index < Count; index++) {
                    yield return _source[index];
                }
            }

            System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
        }

        private static void EnsureObjectExportColumnAvailable(int existingColumnCount) {
            if (existingColumnCount >= ExcelA1.MaxColumns) {
                throw new InvalidDataException($"Object insertion exceeds Excel's {ExcelA1.MaxColumns}-column limit.");
            }
        }

        private static void ValidateObjectExportDenseDimensions(int rowCount, int columnCount, bool includeHeaderRow) {
            if (columnCount > ExcelA1.MaxColumns) {
                throw new InvalidDataException($"Object insertion exceeds Excel's {ExcelA1.MaxColumns}-column limit.");
            }

            long materializedCells = (long)(rowCount + (includeHeaderRow ? 1 : 0)) * Math.Max(1, columnCount);
            if (materializedCells > ObjectExportMaximumMaterializedCells) {
                throw new InvalidDataException(
                    $"Object insertion would materialize {materializedCells} cells, exceeding the {ObjectExportMaximumMaterializedCells}-cell safety limit.");
            }
        }

        private static object? NullObjectSelector<T>(T row) => null;

        internal static ExcelTabularCellValues CreateExplicitObjectExportCellValues<T>(
            IReadOnlyList<T> rows,
            IReadOnlyList<Func<T, object?>> selectors,
            out Type?[] inferredColumnTypes) {
            var values = new ExcelTabularCellValues(selectors.Count, rows.Count);
            inferredColumnTypes = new Type?[selectors.Count];
            if (rows is ObjectExportRowSnapshot<T> snapshot && selectors is Func<T, object?>[] selectorArray) {
                FillOwnedObjectExportValues(snapshot, selectorArray, values, inferredColumnTypes);
                return values;
            }

            int index = 0;
            for (int r = 0; r < rows.Count; r++) {
                for (int c = 0; c < selectors.Count; c++) {
                    object? value = selectors[c](rows[r]);
                    values.Set(index++, value);
                    UpdateObjectExportColumnType(inferredColumnTypes, c, value);
                }
            }

            return values;
        }
    }
}
