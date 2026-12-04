using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Reflects native record changes back into the editable worksheet after a committed save.</summary>
    internal static class XlsbWorksheetIdentity {
        internal static void Restore(ExcelSheet sheet, XlsbSheet native) {
            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            if (native.UsedRange != null) {
                OfficeXmlNode dimension = XlsbWorksheetMarkup.Child(worksheet, "dimension");
                if (dimension.IsNone) {
                    OfficeXmlNode properties = XlsbWorksheetMarkup.Child(worksheet, "sheetPr");
                    dimension = worksheet.InsertBefore(XlsbWorksheetMarkup.Create(worksheet, "dimension"),
                        properties.Exists ? properties.NextSibling : worksheet.FirstChild);
                }
                dimension.SetAttribute("ref", native.UsedRange.ToA1Reference());
            }
            RestoreFormulas(sheet, native.Cells);
            if (!string.IsNullOrEmpty(native.Properties?.CodeName)) {
                OfficeXmlNode properties = XlsbWorksheetMarkup.Child(worksheet, "sheetPr");
                if (properties.IsNone)
                    properties = worksheet.InsertBefore(XlsbWorksheetMarkup.Create(worksheet, "sheetPr"), worksheet.FirstChild);
                properties.SetAttribute("codeName", native.Properties!.CodeName);
            }
        }

        private static void RestoreFormulas(ExcelSheet sheet, IReadOnlyList<XlsbCell> nativeCells) {
            foreach (XlsbCell native in nativeCells) {
                if (native.FormulaText == null
                    && (native.FormulaBytes == null || native.Kind != XlsbCellValueKind.Text || native.Value is not "")) continue;
                ExcelGridCell? cell = sheet.TryGetExistingCell(native.Row, native.Column);
                if (cell == null) continue;
                if (cell.CellFormula is ExcelGridFormula formula) {
                    if (native.FormulaText != null) formula.Text = native.FormulaText;
                } else if (native.FormulaText == null) {
                    cell.InlineString = default;
                    cell.ValueType = ExcelCellValueType.String;
                    cell.ValueText = string.Empty;
                }
            }
        }
    }
}
