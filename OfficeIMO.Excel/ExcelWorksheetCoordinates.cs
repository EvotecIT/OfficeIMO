using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Resolves omitted row and cell coordinates without changing the worksheet.</summary>
    internal static class ExcelWorksheetCoordinates {
        internal static int GetRowIndex(OfficeXmlNode row, ref int previousRowIndex) {
            uint index = row.Attribute("r") is string reference ? XmlConvert.ToUInt32(reference) : 0U;
            if (index > 0U) {
                return previousRowIndex = checked((int)index);
            }

            foreach (OfficeXmlNode cell in row.Children(OfficeXmlNamespaces.SpreadsheetML, "c")) {
                if (ExcelA1.TryParseCellReferenceFast(cell.Attribute("r").AsSpan(), out int referencedRow, out _)) {
                    return previousRowIndex = referencedRow;
                }
            }
            return ++previousRowIndex;
        }

        internal static int GetColumnIndex(string? reference, ref int nextColumnIndex) {
            int columnIndex = string.IsNullOrEmpty(reference)
                ? nextColumnIndex
                : ExcelA1.ParseColumnIndexFromCellReferenceFast(reference);
            if (columnIndex <= 0) columnIndex = nextColumnIndex;
            nextColumnIndex = columnIndex + 1;
            return columnIndex;
        }
    }
}
