using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Adds an empty cell for each address of the range that has none.</summary>
        internal void EnsureCells(int firstRow, int firstColumn, int lastRow, int lastColumn) => WriteLock(() => {
            for (int row = firstRow; row <= lastRow; row++) {
                for (int column = firstColumn; column <= lastColumn; column++) GetCell(row, column);
            }
        });

        /// <summary>Writes the look of a table into the formats of its cells. Formatting set on a cell itself stays, as it does in Excel.</summary>
        internal void ApplyTableVisual(ExcelTableVisual table, int firstRow, int firstColumn, int lastRow, int lastColumn) => WriteLock(() => {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            _excelDocument.EditCellStyles(styles => {
                var indexes = new Dictionary<(uint Style, ExcelTableCellVisual Visual), uint>();
                for (int row = firstRow; row <= lastRow; row++) {
                    for (int column = firstColumn; column <= lastColumn; column++) {
                        if (!table.TryResolve(row, column, out ExcelTableCellVisual? visual)) continue;
                        ExcelGridCell cell = GetCell(row, column);
                        uint style = cell.StyleIndex ?? 0U;
                        if (!indexes.TryGetValue((style, visual!), out uint index)) {
                            index = DeriveTableCellStyle(styles, style, visual!, ReadCellStyleSnapshot(style, workbook, styles.Root));
                            indexes.Add((style, visual!), index);
                        }
                        if (index != style) cell.StyleIndex = index;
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
