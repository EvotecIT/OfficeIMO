using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Selects one example of each simple grid shape for package validation.</summary>
    internal static class ExcelGridValidationShapes {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        internal static ExcelWorksheetGrid? Reduce(ExcelWorksheetGrid source) {
            var reduced = new ExcelWorksheetGrid(source.Root.Tree!.Namespaces) { Metadata = source.Metadata };
            var rows = new HashSet<string>(StringComparer.Ordinal);
            var cells = new HashSet<CellShape>();
            if (source.Root.HasAttributes || ExcelGridMarkup.ChildCount(source.Root) != source.Rows.Count) return null;

            foreach (ExcelGridRow row in source.Rows) {
                if (row.RowIndex is not uint rowIndex || rowIndex < 1U || rowIndex > ExcelA1.MaxRows
                    || ExcelGridMarkup.ChildCount(row.Markup) != row.MarkupCells.Count) return null;

                bool newRow = rows.Add(string.Join("|", row.Markup.Attributes()
                    .Where(static attribute => attribute.LocalName != "r")
                    .Select(static attribute => attribute.NamespaceUri + "|" + attribute.LocalName + "=" + attribute.Value)));
                ExcelGridRow? example = newRow ? CopyRow(reduced, row, rowIndex) : null;

                for (int index = 0; index < row.CompactCount; index++) {
                    ref ExcelStoredCell value = ref row.CompactCellAt(index);
                    if (value.ValueType is not (null or ExcelCellValueType.Number or ExcelCellValueType.SharedString or ExcelCellValueType.String)) return null;
                    if (!cells.Add(new CellShape(value.HasStyle ? value.Style : null, value.ValueType, value.HasValue ? 4 : 0, null, null))) continue;
                    example ??= CopyRow(reduced, row, rowIndex);
                    example.InsertCompactCell(example.CompactCount, value, 4);
                }

                foreach (ExcelGridCell cell in row.MarkupCells) {
                    if (!TryGetShape(cell, out CellShape shape)) return null;
                    if (!cells.Add(shape)) continue;
                    example ??= CopyRow(reduced, row, rowIndex);
                    example.Append(cell.Clone());
                }
            }
            return reduced;
        }

        private static ExcelGridRow CopyRow(ExcelWorksheetGrid target, ExcelGridRow source, uint index) {
            ExcelGridRow copy = target.AppendRow();
            copy.RowIndex = index;
            ExcelGridMarkup.CopyAttributes(source.Markup, copy.Markup, "r");
            return copy;
        }

        private static bool TryGetShape(ExcelGridCell cell, out CellShape shape) {
            shape = default;
            if (cell.ValueType is not (null or ExcelCellValueType.Number or ExcelCellValueType.SharedString or ExcelCellValueType.String)) return false;
            foreach (OfficeXmlAttribute attribute in cell.Markup.Attributes()) {
                if (attribute.NamespaceUri.Length != 0 || attribute.LocalName is not ("r" or "s" or "t" or "cm" or "vm")) return false;
            }

            int children = 0;
            foreach (OfficeXmlNode child in cell.Markup.Children()) {
                if (child.Is(Spreadsheet, "f") && children == 0) {
                    foreach (OfficeXmlAttribute attribute in child.Attributes()) {
                        if (attribute.NamespaceUri.Length != 0 || attribute.LocalName != "ca") return false;
                    }
                    children = child.BooleanAttribute("ca") == true ? 2 : 1;
                } else if (child.Is(Spreadsheet, "v") && (children & 4) == 0 && !child.HasAttributes) {
                    children |= 4;
                } else {
                    return false;
                }
            }
            shape = new CellShape(cell.StyleIndex, cell.ValueType, children, cell.CellMetadataIndex, cell.ValueMetadataIndex);
            return true;
        }

        private readonly record struct CellShape(uint? Style, ExcelCellValueType? Type, int Children, uint? Metadata, uint? ValueMetadata);
    }
}
