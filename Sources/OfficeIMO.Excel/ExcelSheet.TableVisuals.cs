using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Adds an empty cell for each address of the range that has none, and takes them off <paramref name="allowance"/>. Adds
        /// nothing when the range needs more, as a small file can claim a range of millions of cells.
        /// </summary>
        internal bool TryAddCells(int firstRow, int firstColumn, int lastRow, int lastColumn, ref long allowance) {
            long remaining = allowance;
            bool added = false;
            WriteLock(() => {
                long missing = (lastRow - firstRow + 1L) * (lastColumn - firstColumn + 1L) - CountCells(firstRow, firstColumn, lastRow, lastColumn);
                if (missing > remaining) return;
                remaining -= missing;
                added = true;
                if (missing == 0) return;
                for (int row = firstRow; row <= lastRow; row++) {
                    for (int column = firstColumn; column <= lastColumn; column++) GetCell(row, column);
                }
            });
            allowance = remaining;
            return added;
        }

        private long CountCells(int firstRow, int firstColumn, int lastRow, int lastColumn) {
            long count = 0;
            if ((lastRow - firstRow + 1L) * (lastColumn - firstColumn + 1L) <= 4096) {
                for (int row = firstRow; row <= lastRow; row++) {
                    for (int column = firstColumn; column <= lastColumn; column++) {
                        if (FindSnapshotCell(row, column, out ExcelStoredCell? compact) != null || compact.HasValue) count++;
                    }
                }
                return count;
            }
            foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(GetOrCreateSheetData())) {
                if (cell.RowIndex >= firstRow && cell.RowIndex <= lastRow && cell.Column is int column && column >= firstColumn && column <= lastColumn) count++;
            }
            return count;
        }

        /// <summary>Writes the look of a table into the formats of the cells it has. Formatting set on a cell itself stays, as it does in Excel.</summary>
        internal void ApplyTableVisual(ExcelTableVisual table) => WriteLock(() => {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            _excelDocument.EditCellStyles(styles => {
                var indexes = new Dictionary<(uint Style, ExcelTableCellVisual Visual), uint>();
                int row = 0;
                foreach (ExcelGridRow gridRow in GetOrCreateSheetData().Rows) {
                    gridRow.ResolveRowIndex(ref row);
                    if (!table.CoversRow(row)) continue;
                    foreach (ExcelGridCell cell in gridRow.Cells()) {
                        if (!table.TryResolve(row, GetColumnIndex(cell.Reference!), out ExcelTableCellVisual? visual)) continue;
                        uint style = GetCellDisplayStyleIndex(cell);
                        if (!indexes.TryGetValue((style, visual!), out uint index)) {
                            index = DeriveTableCellStyle(styles, style, visual!, ReadCellStyleSnapshot(style, workbook, styles.Root));
                            indexes.Add((style, visual!), index);
                        }
                        if (index != (cell.StyleIndex ?? 0U)) cell.StyleIndex = index;
                    }
                }
                return true;
            });
        });

        private static uint DeriveTableCellStyle(ExcelStylesheet styles, uint index, ExcelTableCellVisual visual, ExcelCellStyleInfo direct) {
            bool bold = visual.Bold && !direct.Bold && !direct.IsExplicitlyNotBold;
            bool color = visual.Text != null && !direct.OverridesTableFontColor;
            if (bold || color) {
                index = styles.DeriveFont(index, font => {
                    if (bold) ExcelStylesheet.SetFontProperty(font, "b", true);
                    if (color) ExcelStylesheet.SetFontColor(font, TableColor(visual.Text!));
                });
            }
            if (visual.Fill != null && !ExcelTableHeaderVisualStyleResolver.HasDirectFill(direct)) {
                index = styles.DeriveFill(index, styles.SolidFill(TableColor(visual.Fill)));
            }
            if (visual.Border != null) {
                (string Name, bool Drawn)[] sides = {
                    ("left", visual.BorderLeft && direct.Border?.Left?.Style == null),
                    ("right", visual.BorderRight && direct.Border?.Right?.Style == null),
                    ("top", visual.BorderTop && direct.Border?.Top?.Style == null),
                    ("bottom", visual.BorderBottom && direct.Border?.Bottom?.Style == null)
                };
                if (sides.Any(side => side.Drawn)) {
                    index = styles.DeriveBorder(index, border => {
                        foreach ((string name, bool drawn) in sides) {
                            if (drawn) ExcelStylesheet.SetBorderSide(border, name, "thin", TableColor(visual.Border));
                        }
                    });
                }
            }
            return index;
        }

        private static ExcelStyleColor TableColor(string color) => new("rgb", color.Length == 6 ? "FF" + color : color);
    }
}
