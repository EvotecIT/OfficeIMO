using System.Diagnostics.CodeAnalysis;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Data;

namespace OfficeIMO.Excel {
    public sealed partial class ExcelTable {
        /// <summary>
        /// Streams this table's data rows as typed models, using its column schema.
        /// Header and totals rows are excluded, including for tables with hidden headers.
        /// Enumerate while the owning workbook remains open; unsaved edits are included.
        /// </summary>
        /// <param name="options">Conversion, culture and safety options for reading the values.</param>
        /// <param name="cancellationToken">Cancels table discovery and row enumeration.</param>
        public IEnumerable<T> RowsAs<
            [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicConstructors)] T>(
            ExcelReaderOptions? options = null,
            CancellationToken cancellationToken = default) {
            ExcelReaderOptions effective = options ?? new ExcelReaderOptions();
            using var linked = CancellationTokenSource.CreateLinkedTokenSource(
                cancellationToken, effective.CancellationToken);
            CancellationToken token = linked.Token;
            token.ThrowIfCancellationRequested();
            var layout = Sheet.GetTableReadLayout(NameOrRange, token);
            if (layout.Range is null) yield break;

            using ExcelWorkbookDataReader reader = Sheet.CreateDataReader(
                effective.ForSheet(Sheet.Name, layout.Range, layout.HasHeaderRow, token));
            DataReaderMappingExtensions.GetConversionOptions(reader, out var culture, out var dateFormats,
                out var converter, out bool strict, out var errorPolicy);
            AutomaticRowMappingPlan<T> plan = AutomaticRowMappingPlan<T>.Create(layout.Columns, strict);
            RowMappingErrorCollector? errors = RowMappingErrorCollector.Create(reader, layout.Columns, errorPolicy);
            while (reader.Read()) {
                token.ThrowIfCancellationRequested();
                if (errors is not null) errors.RowNumber++;
                if (effective.SkipEmptyMappedRows && !plan.HasMappedValue(reader)) continue;
                bool isMapped = plan.TryMapReaderRow(reader, plan.Qualify(reader, converter), culture, dateFormats, converter,
                    errorPolicy, errors, out T row);
                token.ThrowIfCancellationRequested();
                if (isMapped) yield return row;
            }
        }
    }

    public partial class ExcelSheet {
        // Resolve the native schema instead of using the first data row as headers.
        // A table wrapper can identify a table by its name, display name or range.
        internal (string? Range, bool HasHeaderRow, string[] Columns) GetTableReadLayout(string nameOrRange, CancellationToken cancellationToken = default) {
            if (DeferredEntry is { } entry && _excelDocument.TryGetDeferredTableParts(entry) is { } tables) {
                ExcelTablePart table = tables.Find(candidate => string.Equals(candidate.Reference, nameOrRange, StringComparison.OrdinalIgnoreCase)
                        || candidate.Matches(nameOrRange))
                    ?? throw new InvalidOperationException($"Table '{nameOrRange}' was not found on worksheet '{Name}'.");
                return TableReadLayout(nameOrRange, table.Reference, table.Columns.ConvertAll(column => column.Name ?? string.Empty).ToArray(),
                    table.HeaderRowCount ?? 1U, table.TotalsRowCount ?? 0U);
            }
            return _excelDocument.ExecuteReadAfterMaterializing(() => {
                ExcelPartRef part = FindTablePartByRangeNameOrDisplayName(nameOrRange);
                if (part.IsNone) throw new InvalidOperationException($"Table '{nameOrRange}' was not found on worksheet '{Name}'.");
                OfficeXmlNode table = part.Root;
                var columns = new List<string>();
                foreach (OfficeXmlNode column in TableColumnsOf(table)) columns.Add(Utilities.ExcelSanitizer.DecodeXString(column.Attribute("name") ?? string.Empty));
                return TableReadLayout(nameOrRange, table.Attribute("ref"), columns.ToArray(),
                    ReadLayoutUInt32(table, "headerRowCount") ?? 1U, ReadLayoutUInt32(table, "totalsRowCount") ?? 0U);
            }, cancellationToken);
        }

        private static (string? Range, bool HasHeaderRow, string[] Columns) TableReadLayout(string nameOrRange, string? range, string[] columns,
            uint headerRowCount, uint totalsRowCount) {
            if (range is null || !ExcelA1.TryParseRange(range, out int firstRow, out int firstColumn,
                    out int lastRow, out int lastColumn)) {
                throw new InvalidOperationException($"Table '{nameOrRange}' has no valid range.");
            }
            if (columns.Length != lastColumn - firstColumn + 1 || columns.Any(string.IsNullOrWhiteSpace)) {
                throw new InvalidOperationException($"Table '{nameOrRange}' has no complete column schema.");
            }
            long dataEnd = (long)lastRow - totalsRowCount;
            string? readRange = dataEnd < firstRow ? null
                : $"{ExcelA1.CellReference(firstRow, firstColumn)}:{ExcelA1.CellReference((int)dataEnd, lastColumn)}";
            return (readRange, headerRowCount > 0, columns);
        }
    }
}
