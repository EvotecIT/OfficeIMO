using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Both snapshots project live markup. A write invalidates them even when the workbook was already dirty.
        private volatile AuthoredColumnWidths? _authoredColumnWidths;
        private volatile TableCatalogSnapshot? _tableCatalog;

        internal bool CanReuseWorksheetMetadataSnapshots => !IsOpenXmlDocumentExposed
            && _directDataSetSaveCandidate == null && !HasMaterializedDirectDataSetFastSaveModel;

        internal void InvalidateWorksheetMetadataSnapshots() {
            if (_authoredColumnWidths != null) _authoredColumnWidths = null;
            if (_tableCatalog != null) _tableCatalog = null;
        }

        internal void RememberAuthoredColumnWidths(ExcelPartRef worksheet, OfficeXmlNode columns, int[] indexes, double[] widths) {
            if (CanReuseWorksheetMetadataSnapshots) {
                _authoredColumnWidths = new AuthoredColumnWidths(worksheet, columns, indexes, widths);
            }
        }

        internal IReadOnlyList<ExcelColumnInfo>? TryReadAuthoredColumnWidths(ExcelSheet sheet, CancellationToken cancellationToken) {
            AuthoredColumnWidths? authored = _authoredColumnWidths;
            if (authored == null || !CanReuseWorksheetMetadataSnapshots
                || authored.Worksheet != ExcelPartRef.WorksheetForMetadata(sheet)
                || authored.Columns != sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "cols")
                || !ReferenceEquals(authored, _authoredColumnWidths)) return null;

            var result = new List<ExcelColumnInfo>(authored.Indexes.Length);
            for (int i = 0; i < authored.Indexes.Length; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                int index = authored.Indexes[i];
                result.Add(new ExcelColumnInfo { StartIndex = index, EndIndex = index, StoredWidth = authored.Widths[i], CustomWidth = true });
            }
            cancellationToken.ThrowIfCancellationRequested();
            return result.AsReadOnly();
        }

        private List<ExcelTableInfo>? TryReadTableCatalog(ExcelPartRef workbook, ExcelPartRef worksheet) {
            TableCatalogSnapshot? catalog = _tableCatalog;
            return catalog != null && CanReuseWorksheetMetadataSnapshots && catalog.Workbook == workbook && catalog.Worksheet == worksheet
                ? CopyTableCatalog(catalog.Tables)
                : null;
        }

        private void RememberTableCatalog(ExcelPartRef workbook, ExcelPartRef worksheet, List<ExcelTableInfo> result) {
            if (CanReuseWorksheetMetadataSnapshots) _tableCatalog = new TableCatalogSnapshot(workbook, worksheet, CopyTableCatalog(result));
        }

        private static List<ExcelTableInfo> CopyTableCatalog(List<ExcelTableInfo> tables) {
            var copy = new List<ExcelTableInfo>(tables.Count);
            foreach (ExcelTableInfo table in tables) {
                var columns = new List<ExcelTableColumnInfo>(table.Columns.Count);
                foreach (ExcelTableColumnInfo column in table.Columns) {
                    columns.Add(new ExcelTableColumnInfo(column.Index, column.Name, column.TotalsRowFunction));
                }
                copy.Add(new ExcelTableInfo(table.Name, table.DisplayName, table.Range, table.SheetName, table.SheetIndex,
                    table.StyleName, table.HasHeaderRow, table.TotalsRowShown, table.HasAutoFilter, table.ShowFirstColumn,
                    table.ShowLastColumn, table.ShowRowStripes, table.ShowColumnStripes, columns));
            }
            return copy;
        }

        private sealed class AuthoredColumnWidths {
            internal readonly ExcelPartRef Worksheet;
            internal readonly OfficeXmlNode Columns;
            internal readonly int[] Indexes;
            internal readonly double[] Widths;

            internal AuthoredColumnWidths(ExcelPartRef worksheet, OfficeXmlNode columns, int[] indexes, double[] widths) {
                Worksheet = worksheet;
                Columns = columns;
                Indexes = indexes;
                Widths = widths;
            }
        }

        private sealed class TableCatalogSnapshot {
            internal readonly ExcelPartRef Workbook;
            internal readonly ExcelPartRef Worksheet;
            internal readonly List<ExcelTableInfo> Tables;

            internal TableCatalogSnapshot(ExcelPartRef workbook, ExcelPartRef worksheet, List<ExcelTableInfo> tables) {
                Workbook = workbook;
                Worksheet = worksheet;
                Tables = tables;
            }
        }
    }
}
