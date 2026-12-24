using System.Text;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

internal static class SpreadsheetAddressConverter {
    internal static SpreadsheetFormulaTranslationResult ExcelFormulaToOpenFormula(string formula) =>
        SpreadsheetFormulaSyntaxTree.Parse(formula ?? string.Empty, SpreadsheetFormulaDialect.ExcelA1)
            .TranslateTo(SpreadsheetFormulaDialect.OpenFormula);

    internal static SpreadsheetFormulaTranslationResult OpenFormulaToExcel(string formula) =>
        SpreadsheetFormulaSyntaxTree.Parse(formula ?? string.Empty, SpreadsheetFormulaDialect.OpenFormula)
            .TranslateTo(SpreadsheetFormulaDialect.ExcelA1);

    internal static string ExcelRangeToOpenAddress(string reference, string? defaultSheetName = null) {
        if (!SpreadsheetRangeReference.TryParse(reference, SpreadsheetAddressDialect.ExcelA1,
                out SpreadsheetRangeReference? parsed)) return string.Empty;
        if (parsed!.Start.SheetName == null && !string.IsNullOrWhiteSpace(defaultSheetName)) {
            string qualified = "'" + defaultSheetName!.Replace("'", "''") + "'!" +
                parsed.Format(SpreadsheetAddressDialect.ExcelA1);
            if (!SpreadsheetRangeReference.TryParse(qualified, SpreadsheetAddressDialect.ExcelA1,
                    out parsed)) return string.Empty;
        }
        return parsed!.Format(SpreadsheetAddressDialect.OpenDocument);
    }

    /// <summary>
    /// The base cell a named range records when its OpenDocument address is a whole row or column: its first cell. Null
    /// when the address starts at a cell, which then is the base.
    /// </summary>
    internal static string? WholeRangeBaseCellAddress(string address) {
        SpreadsheetCellReference start = SpreadsheetRangeReference.Parse(address, SpreadsheetAddressDialect.OpenDocument).Start;
        if (start.IsCell) return null;
        string sheet = start.SheetName == null ? string.Empty : "$'" + start.SheetName.Replace("'", "''") + "'";
        return sheet + "." + ToA1(checked((int)(start.Row ?? 1)), start.Column ?? 1);
    }

    internal static string OpenAddressToExcel(string address) =>
        SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.OpenDocument,
            out SpreadsheetRangeReference? parsed)
            && parsed!.TryFormat(SpreadsheetAddressDialect.ExcelA1, out string formatted)
            ? formatted
            : string.Empty;

    internal static string ToA1(int row, int column) {
        ArgumentOutOfRangeException.ThrowIfLessThan(row, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);
        int value = column;
        var letters = new StringBuilder();
        while (value > 0) {
            value--;
            letters.Insert(0, (char)('A' + value % 26));
            value /= 26;
        }
        return letters.ToString() + row.ToString(CultureInfo.InvariantCulture);
    }
}
