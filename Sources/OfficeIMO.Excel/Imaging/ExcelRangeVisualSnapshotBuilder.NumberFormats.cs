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
            text.Length > 0 && !ExcelFormulaShape.IsErrorLiteral(text) && SpreadsheetNumberFormatDisplay.AddsTextLiterals(style.NumberFormatCode)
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
            if (sheet.TryGetIsoDate(cell.Row, cell.Column, out DateTime date, out double serial))
                return string.IsNullOrWhiteSpace(number.Code) || string.Equals(number.Code, "General", StringComparison.OrdinalIgnoreCase) ? cell.Text
                    : ExcelNumberFormatDisplay.FormatDateTimeText(date, number.Id, number.Code!, serial, sheet.Document.DateSystem, culture) ?? cell.Text;
            return sheet.GetCellValueSnapshot(cell.Row, cell.Column).Value switch {
                // General shows the plain value, not the text of the cell's own format.
                double value => ExcelNumberFormatDisplay.FormatNumericText(value, number.Id, number.Code,
                    value.ToString(culture ?? CultureInfo.InvariantCulture), sheet.Document.DateSystem, culture),
                string text when ExcelFormulaShape.IsErrorLiteral(text) => cell.Text,
                string text when SpreadsheetNumberFormatDisplay.AddsTextLiterals(number.Code) => SpreadsheetNumberFormatDisplay.FormatTextValue(text, number.Code),
                // The rule replaces the cell's own format, so the words that format added go as well.
                string text when SpreadsheetNumberFormatDisplay.AddsTextLiterals(cell.Style.NumberFormatCode) => text,
                _ => cell.Text
            };
        }

        /// <summary>Takes the color a number format selects, such as <c>[Red]</c>, from the rule's format instead of the cell's.</summary>
        private static ExcelCellStyleInfo ApplyConditionalNumberColor(ExcelSheet sheet, ExcelVisualCell cell,
            ExcelConditionalCellFormat format, ExcelCellStyleInfo style) {
            if (format.NumberFormat is null || !string.IsNullOrWhiteSpace(format.FontColorArgb)) return style;
            ExcelCellData data = sheet.GetCellValueSnapshot(cell.Row, cell.Column);
            if (data.Value is double value && ExcelNumberFormatDisplay.GetNumericFormatColor(value,
                cell.Style.NumberFormatId, cell.Style.NumberFormatCode) != null)
                style.FontColorArgb = sheet.Cell(cell.Row, cell.Column).GetStyle().FontColorArgb;
            ApplyNumericFormatColor(style, data);
            return style;
        }

        /// <summary>Replaces the words the cell's own format added to its runs with those of the conditional rule.</summary>
        private static IReadOnlyList<ExcelVisualTextRun> FormatConditionalRuns(ExcelVisualCell cell, ExcelConditionalCellFormat format) {
            IReadOnlyList<ExcelVisualTextRun> runs = cell.RichTextRuns;
            if (format.NumberFormat is not { } number || runs.Count == 0) return runs;
            if (SpreadsheetNumberFormatDisplay.AddsTextLiterals(cell.Style.NumberFormatCode)) {
                int before = 0, literals = 0, values = 0;
                SpreadsheetNumberFormatDisplay.ComposeTextValue(string.Empty, cell.Style.NumberFormatCode, (literal, value) => {
                    if (value) values++;
                    else if (literal.Length > 0) {
                        literals++;
                        if (values == 0) before++;
                    }
                });
                // A format of words alone keeps none of the runs to restore.
                runs = values == 0 ? Array.Empty<ExcelVisualTextRun>() : runs.Skip(before).Take((runs.Count - literals) / values).ToList();
            }
            return ApplyTextFormat(runs, cell.Style.CopyWithNumberFormat(number.Id, number.Code));
        }
    }
}
