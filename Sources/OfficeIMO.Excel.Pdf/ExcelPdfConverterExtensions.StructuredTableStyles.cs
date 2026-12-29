using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// The tables and pivot tables of a workbook, each list read once for all of its sheets: reading them again for
        /// every sheet made the time grow with the square of the sheet count.
        /// </summary>
        private sealed class WorkbookTableSource {
            private readonly Lazy<IReadOnlyList<ExcelTableInfo>> _tables;
            private readonly Lazy<IReadOnlyList<ExcelPivotTableInfo>> _pivotTables;

            internal WorkbookTableSource(ExcelDocument document) {
                Document = document;
                _tables = new Lazy<IReadOnlyList<ExcelTableInfo>>(document.GetTables);
                _pivotTables = new Lazy<IReadOnlyList<ExcelPivotTableInfo>>(() => {
                    try {
                        return document.GetPivotTables();
                    } catch (InvalidOperationException) {
                        return Array.Empty<ExcelPivotTableInfo>();
                    }
                });
            }

            internal ExcelDocument Document { get; }
            internal IReadOnlyList<ExcelTableInfo> Tables => _tables.Value;
            internal IReadOnlyList<ExcelPivotTableInfo> PivotTables => _pivotTables.Value;
        }

        private static IReadOnlyList<ExcelTableVisual> ReadStructuredTableVisuals(
            WorkbookTableSource source,
            string sheetName,
            ExcelPdfExportOptions options) {
            var visuals = new List<ExcelTableVisual>();
            foreach (ExcelTableInfo table in source.Tables) {
                if (!string.Equals(table.SheetName, sheetName, StringComparison.OrdinalIgnoreCase) ||
                    !ExcelA1.TryParseRange(table.Range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    continue;
                }

                ExcelBuiltInTableStylePalette? palette = null;
                if (options.Uses(ExcelPdfWorksheetFeatures.CellStyles) && !ExcelBuiltInTableStylePaletteResolver.TryCreate(
                        source.Document,
                        table.StyleName,
                        out palette)) {
                    if (!string.IsNullOrWhiteSpace(table.StyleName)) {
                        AddWarning(
                            options,
                            sheetName,
                            "worksheet-table-style",
                            $"Excel table '{table.DisplayName}' uses custom or unknown style '{table.StyleName}'. Its values and direct cell formatting were preserved, but the table style could not be projected.");
                    }
                }

                visuals.Add(new ExcelTableVisual(
                    firstRow,
                    firstColumn,
                    lastRow,
                    lastColumn,
                    table.HasHeaderRow,
                    table.TotalsRowShown,
                    table.FirstColumn,
                    table.LastColumn,
                    table.BandedRows,
                    table.BandedColumns,
                    palette));
            }

            if (options.Uses(ExcelPdfWorksheetFeatures.CellStyles)) AddPivotTableVisuals(source, sheetName, visuals);
            return visuals;
        }

        private static Dictionary<(int Row, int Column), PdfCore.PdfCanvasTableHeaderScope>? CreateStructuredTableHeaderScopes(
            string?[,]? references, IReadOnlyList<ExcelTableVisual> tables,
            IReadOnlyList<int> rows, int columnOffset, int columns) {
            if (references == null || tables.Count == 0) return null;
            var scopes = new Dictionary<(int Row, int Column), PdfCore.PdfCanvasTableHeaderScope>();
            for (int row = 0; row < rows.Count; row++) {
                for (int column = 0; column < columns; column++) {
                    int sourceColumn = column + columnOffset;
                    if (rows[row] >= references.GetLength(0) || sourceColumn >= references.GetLength(1)) continue;
                    string? reference = references[rows[row], sourceColumn];
                    if (string.IsNullOrEmpty(reference)) continue;
                    var source = ExcelA1.ParseCellRef(reference!);
                    if (tables.Any(table => table.IsHeaderCell(source.Row, source.Col)))
                        scopes[(row, column)] = PdfCore.PdfCanvasTableHeaderScope.Column;
                }
            }
            return scopes.Count == 0 ? null : scopes;
        }

        /// <summary>
        /// A pivot table prints with its pivot style: a coloured header row and a bold grand total
        /// row with a rule above it. The built-in pivot styles share their palettes with the table
        /// style of the same family and number, so the pivot area is drawn with that palette.
        /// </summary>
        private static void AddPivotTableVisuals(WorkbookTableSource source, string sheetName, List<ExcelTableVisual> visuals) {
            foreach (ExcelPivotTableInfo pivot in source.PivotTables) {
                if (!string.Equals(pivot.SheetName, sheetName, StringComparison.OrdinalIgnoreCase) ||
                    string.IsNullOrWhiteSpace(pivot.PivotStyle) ||
                    !pivot.PivotStyle!.StartsWith("PivotStyle", StringComparison.OrdinalIgnoreCase) ||
                    !ExcelA1.TryParseRange(pivot.Location ?? string.Empty, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) ||
                    lastRow <= firstRow) {
                    continue;
                }

                string tableStyle = "TableStyle" + pivot.PivotStyle.Substring("PivotStyle".Length);
                if (!ExcelBuiltInTableStylePaletteResolver.TryCreate(source.Document, tableStyle, out ExcelBuiltInTableStylePalette? palette)) {
                    continue;
                }

                bool hasGrandTotal = pivot.RowGrandTotals != false && pivot.RowFields.Count > 0;
                visuals.Add(new ExcelTableVisual(
                    firstRow,
                    firstColumn,
                    lastRow,
                    lastColumn,
                    hasHeader: true,
                    hasTotals: hasGrandTotal,
                    showFirstColumn: false,
                    showLastColumn: false,
                    showRowStripes: false,
                    showColumnStripes: false,
                    palette!));
            }
        }

        private static ExcelTableCellVisual? GetStructuredTableCellVisual(
            IReadOnlyList<ExcelTableVisual>? tables,
            string?[,]? cellReferences,
            int row,
            int column) {
            if (tables == null || tables.Count == 0 || cellReferences == null ||
                row < 0 || column < 0 ||
                row >= cellReferences.GetLength(0) || column >= cellReferences.GetLength(1)) {
                return null;
            }

            string? reference = cellReferences[row, column];
            if (string.IsNullOrWhiteSpace(reference)) {
                return null;
            }

            (int Row, int Col) cell = ExcelA1.ParseCellRef(reference!.Replace("$", string.Empty));
            if (cell.Row <= 0 || cell.Col <= 0) {
                return null;
            }

            for (int index = tables.Count - 1; index >= 0; index--) {
                if (tables[index].TryResolve(cell.Row, cell.Col, out ExcelTableCellVisual? visual)) {
                    return visual;
                }
            }

            return null;
        }
    }
}
