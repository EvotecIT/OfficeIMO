using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Makes a table column a calculated column: the formula is stored on the column and written to every data row
        /// (replacing what the column held), and empty cells of rows the table gains later through <see cref="AppendDataTableToTable"/> or <see cref="ResizeTable"/> get it too.
        /// </summary>
        /// <param name="tableOrRange">Table range, name, or display name.</param>
        /// <param name="columnName">Header name of the column.</param>
        /// <param name="formula">
        /// Formula for one row, with or without a leading <c>=</c>. Structured references such as <c>[@Qty]*[@Price]</c>
        /// are stored in the form Excel writes, <c>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]</c>.
        /// </param>
        internal void SetTableCalculatedColumn(string tableOrRange, string columnName, string formula) {
            if (string.IsNullOrWhiteSpace(tableOrRange)) throw new ArgumentNullException(nameof(tableOrRange));
            if (string.IsNullOrWhiteSpace(columnName)) throw new ArgumentNullException(nameof(columnName));
            if (string.IsNullOrWhiteSpace(formula)) throw new ArgumentNullException(nameof(formula));
            MaterializePendingDirectCellValues();

            (int FirstRow, int LastRow, int Column) target = default;
            string stored = string.Empty;
            WriteLock(() => {
                (ExcelPartRef tablePart, OfficeXmlNode column, int index, (int FirstRow, int LastRow) rows) = FindCalculatedColumn(tableOrRange, columnName);
                OfficeXmlNode table = tablePart.Root;
                string tableName = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty;
                stored = NormalizeCalculatedColumnFormula(tableName, formula);
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode existing = column.Child(spreadsheet, "calculatedColumnFormula");
                if (existing.IsNone) existing = column.InsertBefore(column.CreateElement(spreadsheet, "calculatedColumnFormula"), column.FirstChild);
                existing.SetInnerText(stored);
                DeferPartSave(tablePart);
                target = (rows.FirstRow, rows.LastRow, index);
            });

            WriteCalculatedColumnCells(target.FirstRow, target.LastRow, target.Column, stored, target.FirstRow, overwrite: true);
        }

        /// <summary>
        /// Stops a table column being a calculated column. Data cells that still hold the column formula are cleared;
        /// cells the caller wrote over the column keep their content.
        /// </summary>
        internal void ClearTableCalculatedColumn(string tableOrRange, string columnName) {
            if (string.IsNullOrWhiteSpace(tableOrRange)) throw new ArgumentNullException(nameof(tableOrRange));
            if (string.IsNullOrWhiteSpace(columnName)) throw new ArgumentNullException(nameof(columnName));
            MaterializePendingDirectCellValues();

            (int FirstRow, int LastRow, int Column) target = default;
            string? previous = null;
            WriteLock(() => {
                (ExcelPartRef tablePart, OfficeXmlNode column, int index, (int FirstRow, int LastRow) rows) = FindCalculatedColumn(tableOrRange, columnName);
                OfficeXmlNode existing = column.Child(OfficeXmlNamespaces.SpreadsheetML, "calculatedColumnFormula");
                if (existing.IsNone) return;
                previous = existing.InnerText;
                existing.Remove();
                DeferPartSave(tablePart);
                target = (rows.FirstRow, rows.LastRow, index);
            });
            if (previous == null) return;

            for (int row = target.FirstRow; row <= target.LastRow; row++) {
                if (!HoldsCalculatedColumnFormula(TryGetExistingCell(row, target.Column), TranslateSharedFormula(previous, row - target.FirstRow, 0))) continue;
                string cell = ExcelA1.CellReference(row, target.Column);
                ClearRange(cell + ":" + cell, ExcelClearOptions.Values | ExcelClearOptions.Formulas);
            }
        }

        /// <summary>Writes each calculated column's formula into the empty cells of the given table rows.</summary>
        internal void FillTableCalculatedColumns(string tableName, int firstRow, int lastRow) {
            if (firstRow > lastRow) return;
            var columns = new List<(int Column, string Formula)>();
            int firstDataRow = firstRow;
            _excelDocument.ExecuteReadAfterMaterializing(() => {
                ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableName, matchRange: false);
                OfficeXmlNode table = tablePart.Root;
                if (table.IsNone || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty, out int tableFirstRow, out int firstColumn, out _, out _)) return 0;
                firstDataRow = tableFirstRow + (int)(ReadLayoutUInt32(table, "headerRowCount") ?? 1U);
                int column = firstColumn;
                foreach (OfficeXmlNode tableColumn in TableColumnsOf(table)) {
                    string? formula = tableColumn.ChildText(OfficeXmlNamespaces.SpreadsheetML, "calculatedColumnFormula");
                    if (!string.IsNullOrWhiteSpace(formula)) columns.Add((column, formula!));
                    column++;
                }
                return 0;
            });
            foreach ((int column, string formula) in columns) WriteCalculatedColumnCells(firstRow, lastRow, column, formula, firstDataRow, overwrite: false);
        }

        // The stored formula is written for the table's first data row, as Excel stores it; relative A1 references move
        // with each row, while absolute and structured references stay as they are.
        private void WriteCalculatedColumnCells(int firstRow, int lastRow, int column, string formula, int firstDataRow, bool overwrite) {
            if (firstRow > lastRow) return;
            bool written = false;
            for (int row = firstRow; row <= lastRow; row++) {
                if (!overwrite && !IsEmptyCell(TryGetExistingCell(row, column))) continue;
                CellFormula(row, column, TranslateSharedFormula(formula, row - firstDataRow, 0));
                written = true;
            }
            if (written) CacheUncachedFormulaResults(firstRow, column, lastRow, column);
        }

        private static bool IsEmptyCell(ExcelGridCell? cell) =>
            cell == null || cell.CellFormula == null && string.IsNullOrEmpty(cell.ValueText) && cell.InlineString.IsNone;

        private static bool HoldsCalculatedColumnFormula(ExcelGridCell? cell, string? formula) =>
            formula != null && cell?.CellFormula?.Text is string text
            && string.Equals(text.TrimStart('=', ' '), formula, StringComparison.Ordinal);

        private (ExcelPartRef TablePart, OfficeXmlNode Column, int ColumnIndex, (int FirstRow, int LastRow) DataRows) FindCalculatedColumn(
            string tableOrRange, string columnName) {
            ExcelPartRef tablePart = FindTablePartByRangeNameOrDisplayName(tableOrRange);
            OfficeXmlNode table = tablePart.Root;
            if (table.IsNone) throw new InvalidOperationException($"Table '{tableOrRange}' was not found on worksheet '{Name}'.");
            if (!ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty, out int firstRow, out int firstColumn, out int lastRow, out _)) {
                throw new InvalidOperationException($"Table '{tableOrRange}' has no valid range.");
            }
            int headerRows = (int)(ReadLayoutUInt32(table, "headerRowCount") ?? 1U);
            int totalsRows = (int)(ReadLayoutUInt32(table, "totalsRowCount") ?? 0U);
            int column = firstColumn;
            string trimmed = columnName.Trim();
            OfficeXmlNode fallback = default;
            int fallbackIndex = 0;
            var dataRows = (firstRow + headerRows, lastRow - totalsRows);
            foreach (OfficeXmlNode tableColumn in TableColumnsOf(table)) {
                string name = Utilities.ExcelSanitizer.DecodeXString(tableColumn.Attribute("name") ?? string.Empty);
                if (string.Equals(name, columnName, StringComparison.OrdinalIgnoreCase)) {
                    return (tablePart, tableColumn, column, dataRows);
                }
                if (fallback.IsNone && string.Equals(name, trimmed, StringComparison.OrdinalIgnoreCase)) {
                    fallback = tableColumn;
                    fallbackIndex = column;
                }
                column++;
            }
            if (fallback.Exists) return (tablePart, fallback, fallbackIndex, dataRows);
            throw new ArgumentException($"Table '{tableOrRange}' has no column '{columnName}'.", nameof(columnName));
        }

        /// <summary>
        /// Rewrites the this-row shorthand of structured references (<c>[@Qty]</c>, <c>[@[Unit Price]]</c>,
        /// <c>Sales[@Qty]</c>) and unqualified column references (<c>[Qty]</c>) into the qualified form Excel stores in
        /// table and cell formulas. Text in string literals and quoted sheet names is left alone.
        /// </summary>
        internal static string NormalizeCalculatedColumnFormula(string tableName, string formula) {
            string text = formula.Trim();
            if (text.StartsWith("=", StringComparison.Ordinal)) text = text.Substring(1).TrimStart();
            var builder = new StringBuilder(text.Length + 32);
            int index = 0;
            while (index < text.Length) {
                char current = text[index];
                if (current is '"' or '\'') {
                    int end = index + 1;
                    while (end < text.Length) {
                        if (text[end] == current) {
                            if (end + 1 < text.Length && text[end + 1] == current) {
                                end += 2;
                                continue;
                            }
                            break;
                        }
                        end++;
                    }
                    end = Math.Min(end, text.Length - 1);
                    builder.Append(text, index, end - index + 1);
                    index = end + 1;
                    continue;
                }

                if (current != '[') {
                    builder.Append(current);
                    index++;
                    continue;
                }

                int close = FindStructuredReferenceEnd(text, index);
                if (close < 0) {
                    builder.Append(text, index, text.Length - index);
                    break;
                }
                if (IsExternalWorkbookQualifier(text, close)) {
                    // [1]Rates!B2 or [Book.xlsx]Rates!B2 names another workbook, not a column of this table.
                    builder.Append(text, index, close - index + 1);
                    index = close + 1;
                    continue;
                }
                string content = text.Substring(index + 1, close - index - 1);
                bool qualified = builder.Length > 0 && IsTableNameCharacter(builder[builder.Length - 1]);
                if (!qualified) builder.Append(tableName);
                if (content.StartsWith("@", StringComparison.Ordinal)) {
                    string rest = CurrentRowColumnText(content);
                    if (rest.Length == 0) builder.Append("[#This Row]");
                    else if (rest[0] == '[') builder.Append("[[#This Row],").Append(rest).Append(']');
                    else builder.Append("[[#This Row],[").Append(rest).Append("]]");
                } else {
                    builder.Append('[').Append(content).Append(']');
                }
                index = close + 1;
            }
            return builder.ToString();
        }

        // A bracket followed by an unquoted sheet name (possibly empty, as in [1]!Name) and '!' is a workbook qualifier.
        private static bool IsExternalWorkbookQualifier(string text, int close) {
            int next = close + 1;
            while (next < text.Length && IsTableNameCharacter(text[next])) next++;
            return next < text.Length && text[next] == '!';
        }

        private static bool IsTableNameCharacter(char value) => char.IsLetterOrDigit(value) || value is '_' or '.' or '\\';

        /// <summary>Finds the bracket closing a structured reference, honouring nested brackets and <c>'</c> escapes.</summary>
        private static int FindStructuredReferenceEnd(string text, int open) {
            int depth = 0;
            for (int index = open; index < text.Length; index++) {
                char value = text[index];
                if (value == '\'' && index + 1 < text.Length) {
                    index++;
                    continue;
                }
                if (value == '[') depth++;
                else if (value == ']' && --depth == 0) return index;
            }
            return -1;
        }
    }
}
