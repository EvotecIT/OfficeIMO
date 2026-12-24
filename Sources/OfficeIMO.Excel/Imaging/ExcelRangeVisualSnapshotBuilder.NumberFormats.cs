using System.Globalization;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel {
    internal static partial class ExcelRangeVisualSnapshotBuilder {
        private static void ApplyNumericFormatColor(ExcelCellStyleInfo style, ExcelCellData data) {
            if (data.Kind is not ExcelCellDataKind.Number and not ExcelCellDataKind.Formula
                || data.Value is not double value) return;
            string? color = ExcelNumberFormatDisplay.GetNumericFormatColor(value,
                style.NumberFormatId, style.NumberFormatCode);
            // Each cell owns a fresh style snapshot. Conditional formatting is
            // applied later and can override this selected number-format color.
            if (color != null) style.FontColorArgb = "FF" + color;
        }

        /// <summary>Adds the words a number format shows around text, as in <c>"Ref "@</c>.</summary>
        private static string ApplyTextFormat(string text, ExcelCellStyleInfo style) =>
            text.Length > 0 && SpreadsheetNumberFormatDisplay.AddsTextLiterals(style.NumberFormatCode)
                ? SpreadsheetNumberFormatDisplay.FormatTextValue(text, style.NumberFormatCode) : text;

        /// <summary>Adds the words of the number format as runs in the cell's own font.</summary>
        private static IReadOnlyList<ExcelVisualTextRun> ApplyTextFormat(IReadOnlyList<ExcelVisualTextRun> runs, ExcelCellStyleInfo style) {
            if (runs.Count == 0 || !SpreadsheetNumberFormatDisplay.AddsTextLiterals(style.NumberFormatCode)) return runs;
            var formatted = new List<ExcelVisualTextRun>(runs.Count + 2);
            SpreadsheetNumberFormatDisplay.ComposeTextValue(string.Empty, style.NumberFormatCode, (literal, value) => {
                if (value) formatted.AddRange(runs);
                else if (literal.Length > 0) formatted.Add(new ExcelVisualTextRun(literal, style.Bold, style.Italic, style.Underline,
                    style.Strikethrough, null, null, null, style.UnderlineStyle));
            });
            return formatted;
        }

        /// <summary>Shows a cell's value through the number format of the conditional rule that applies to it.</summary>
        private static string FormatConditionalText(ExcelSheet sheet, ExcelVisualCell cell, ExcelConditionalCellFormat format, CultureInfo? culture) {
            if (format.NumberFormat is not { } number || cell.CoveredByMerge) return cell.Text;
            return sheet.GetCellValueSnapshot(cell.Row, cell.Column).Value switch {
                double value => ExcelNumberFormatDisplay.FormatNumericText(value, number.Id, number.Code, cell.Text, sheet.Document.DateSystem, culture),
                string text when SpreadsheetNumberFormatDisplay.AddsTextLiterals(number.Code) => SpreadsheetNumberFormatDisplay.FormatTextValue(text, number.Code),
                _ => cell.Text
            };
        }
    }
}
