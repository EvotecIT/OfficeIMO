using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>
    /// Rewrites what BIFF8 has no record for into forms it holds: tables become plain cells that keep the look of the table
    /// style, references to tables become cell ranges, dynamic arrays become array formulas with a fixed range, and validation
    /// formulas that refer to another sheet become names. The work
    /// happens on a copy, so the saved workbook keeps its tables and formulas.
    /// </summary>
    internal sealed class LegacyXlsSimplifiedWorkbook {
        private const int Main = OfficeXmlNamespaces.SpreadsheetML;
        private const string SpillFunction = "_xlfn.ANCHORARRAY", IntersectionFunction = "_xlfn.SINGLE";

        private readonly ExcelSheet[] _sheets;
        // How many empty cells tables and arrays may add: as many as the workbook has, and enough for a small one.
        private long _cellAllowance = 250_000;
        private readonly ExcelCellMetadataIndex? _metadata;
        private readonly Dictionary<string, ExcelTableInfo> _tables = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<(string Sheet, int Row, int Column), string> _spillRanges = new();

        private LegacyXlsSimplifiedWorkbook(ExcelDocument document) {
            _sheets = document.Sheets.ToArray();
            _metadata = document.FormulaWorkbookModel.CellMetadata;
            foreach (ExcelSheet sheet in _sheets) _cellAllowance += ExcelWorksheetScan.ReadCells(sheet.GetWorksheetGridIncludingPendingCells()).LongCount();
            foreach (ExcelTableInfo table in document.GetTables()) {
                _tables[table.DisplayName] = table;
                _tables[table.Name] = table;
            }
        }

        /// <summary>A copy of the workbook to write instead, or null when BIFF8 can hold the workbook's tables and arrays as they are.</summary>
        internal static ExcelDocument? Create(ExcelDocument document) {
            if (!NeedsSimplifying(document)) return null;
            ExcelDocument copy;
            using (Stream package = document.CapturePackageSnapshot()) {
                copy = ExcelDocument.Load(package, new ExcelLoadOptions { MaxInputBytes = Math.Max(package.Length, ExcelLoadOptions.DefaultMaxInputBytes) });
            }
            try {
                new LegacyXlsSimplifiedWorkbook(copy).Simplify(copy);
                return copy;
            } catch {
                copy.Dispose();
                throw;
            }
        }

        private static bool NeedsSimplifying(ExcelDocument document) {
            ExcelSheet[] sheets = document.Sheets.ToArray();
            return document.HasCellMetadataPart
                || sheets.Any(static sheet => ExcelSheet.EnumerateDataValidationRules(sheet.WorksheetMetadataRoot).Any(static entry => NeedsName(entry.Item1, entry.Item2)))
                || sheets.Any(sheet => ExcelPartRef.Worksheet(sheet).FirstPartOfKind(ExcelPartKind.Table).Exists)
                || LegacyXlsExternSheetTable.EnumerateFormulaTexts(document, sheets).Any(CallsArrayOperator);
        }

        private static bool NeedsName(OfficeXmlNode rule, bool extended) =>
            ExcelSheet.NeedsNameInXls(ExcelSheet.ReadDataValidationFormula(rule, extended, "formula1"))
                || ExcelSheet.NeedsNameInXls(ExcelSheet.ReadDataValidationFormula(rule, extended, "formula2"));

        private static bool CallsArrayOperator(string formula) =>
            formula.IndexOf(SpillFunction, StringComparison.OrdinalIgnoreCase) >= 0
            || formula.IndexOf(IntersectionFunction, StringComparison.OrdinalIgnoreCase) >= 0;

        private void Simplify(ExcelDocument document) {
            // Cells may leave out their address. The steps below need it.
            foreach (ExcelSheet sheet in _sheets) sheet.NormalizeImplicitCellReferences();
            NoteNewerErrors(document);
            foreach (ExcelSheet sheet in _sheets) FixDynamicArrays(sheet);
            foreach (ExcelSheet sheet in _sheets) RewriteFormulas(sheet);
            RewriteDefinedNames(document);
            foreach (ExcelSheet sheet in _sheets) sheet.NameRuleFormulasForXls();
            foreach (ExcelSheet sheet in _sheets) RemoveTables(document, sheet);
        }

        /// <summary>
        /// Reports the cells whose error BIFF8 has no code for. They are written with the error the cell stores for this case,
        /// which is #VALUE! in Excel's own files too.
        /// </summary>
        private void NoteNewerErrors(ExcelDocument document) {
            RichValueErrorLookup errors = RichValueErrorLookup.TryFromWorkbook(ExcelPartRef.Workbook(document));
            foreach (ExcelSheet sheet in _sheets) {
                foreach (var cells in sheet.GetWorksheetGridIncludingPendingCells().Rows
                    // A newer error is in the cell's metadata, which only markup has.
                    .SelectMany(static row => row.MarkupCellsBesideStoredFormulas).Where(static cell => cell.ValueType == ExcelCellValueType.Error)
                    .Select(cell => (cell.Reference, Stored: cell.ValueText, Newer: errors.Find(cell.ValueMetadataIndex)))
                    .Where(static cell => cell.Newer != null).GroupBy(static cell => (cell.Newer!.Text, cell.Stored)).ToList()) {
                    LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.FormulaResult, sheet,
                        $"The .xls format has no {(cells.Key.Text == null ? "place for the details of newer errors" : cells.Key.Text + " error")}, so on worksheet '{sheet.Name}' these cells show {cells.Key.Stored} instead: {string.Join(", ", cells.Select(static cell => cell.Reference))}.");
                }
            }
        }

        /// <summary>Notes the range each dynamic array fills now, and gives the array a cell for every member.</summary>
        private void FixDynamicArrays(ExcelSheet sheet) {
            if (_metadata == null) return;
            var spilling = new List<string>();
            var shortened = new List<string>();
            foreach (ExcelGridCell cell in ExcelWorksheetScan.FormulaCells(sheet.GetWorksheetGridIncludingPendingCells()).ToList()) {
                ExcelGridFormula formula = cell.CellFormula!;
                if (formula.FormulaType != ExcelFormulaKind.Array || cell.CellMetadataIndex is not uint index
                    || _metadata.DynamicArray(index)?.Dynamic != true || cell.Reference == null
                    || !TryParseArea(formula.Reference ?? cell.Reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) continue;
                (int row, int column) = ExcelA1.ParseCellRef(cell.Reference);
                if (lastRow <= LegacyXlsWriter.Biff8MaxRows && lastColumn <= LegacyXlsWriter.Biff8MaxColumns
                    && !sheet.TryAddCells(firstRow, firstColumn, lastRow, lastColumn, ref _cellAllowance)) {
                    shortened.Add(cell.Reference);
                    formula.Reference = cell.Reference;
                    (firstRow, firstColumn, lastRow, lastColumn) = (row, column, row, column);
                }
                _spillRanges[(sheet.Name.ToUpperInvariant(), row, column)] = AbsoluteRange(firstRow, firstColumn, lastRow, lastColumn);
                bool oneCell = firstRow == lastRow && firstColumn == lastColumn;
                if (!oneCell || !ReturnsOneValue(formula.Text)) spilling.Add(cell.Reference);
            }

            if (spilling.Count != 0) {
                LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.DynamicArray, sheet,
                    $"The .xls format has no spilling formulas, so on worksheet '{sheet.Name}' they become array formulas that keep the cells they fill now: {string.Join(", ", spilling)}.");
            }
            if (shortened.Count != 0) {
                LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.DynamicArray, sheet,
                    $"On worksheet '{sheet.Name}' these formulas claim far more cells than the workbook has, so they fill only their first cell: {string.Join(", ", shortened)}.");
            }
        }

        /// <summary>
        /// Whether a formula can never spill, although it is marked as an array: it works on single cells and constants, and
        /// gives ranges only to functions that make one value of them.
        /// </summary>
        private static bool ReturnsOneValue(string formula) {
            // The open parentheses, each with its function, the argument it is at and whether ranges are allowed around it.
            var open = new Stack<(string? Function, int Argument, bool Ranges)>();
            string? next = null;
            bool ranges = false, afterReference = false;
            int braces = 0;
            void Enter(string? function, int argument, bool around) {
                open.Push((function, argument, around));
                ranges = around || function != null && ExcelSheet.ReducesRange(function, argument);
            }
            foreach (ExcelFormulaSyntaxNode node in ExcelFormulaSyntaxTree.Parse(formula).Nodes) {
                switch (node) {
                    case ExcelFormulaTextSyntax text:
                        if (!ranges && afterReference && text.Text[0] == '#') return false;
                        foreach (char character in text.Text) {
                            if (character is '{' or ':' && !ranges) return false;
                            if (character == '{') braces++;
                            else if (character == '}') braces--;
                            else if (character == '(') {
                                Enter(next, 0, ranges);
                                next = null;
                            } else if (character == ')') {
                                if (open.Count == 0) return false;
                                ranges = open.Pop().Ranges;
                            } else if (character == ',' && braces == 0 && open.Count != 0) {
                                (string? function, int argument, bool around) = open.Pop();
                                Enter(function, argument + 1, around);
                            }
                        }
                        break;
                    case ExcelFormulaFunctionSyntax function:
                        next = function.Name.ToUpperInvariant();
                        if (next.StartsWith("_XLFN.", StringComparison.Ordinal)) next = next.Substring(6);
                        if (!ranges && (next is "INDEX" or "OFFSET" or "INDIRECT" or "XLOOKUP" || !ExcelFormulaCapabilities.IsBuiltInFunction(next)
                            || ExcelFormulaCapabilities.IsArrayFunction(next))) return false;
                        break;
                    case ExcelFormulaReferenceSyntax reference when !ranges && reference.Reference.Kind != ExcelReferenceKind.Cell:
                    case ExcelFormulaStructuredReferenceSyntax when !ranges:
                    case ExcelFormulaNameSyntax name when !ranges && name.Name.ToUpperInvariant() is not ("TRUE" or "FALSE"):
                        return false;
                }
                afterReference = node is ExcelFormulaReferenceSyntax;
            }
            return true;
        }

        private void RewriteFormulas(ExcelSheet sheet) {
            List<ExcelGridCell> cells = ExcelWorksheetScan.FormulaCells(sheet.GetWorksheetGridIncludingPendingCells()).Where(cell => cell.Reference != null).ToList();
            var shared = new Dictionary<uint, (string Text, int Row, int Column)>();
            foreach (ExcelGridCell cell in cells) {
                ExcelGridFormula formula = cell.CellFormula!;
                if (formula.FormulaType != ExcelFormulaKind.Shared || formula.SharedIndex is not uint index || shared.ContainsKey(index)) continue;
                string text = formula.Text;
                (int row, int column) = ExcelA1.ParseCellRef(cell.Reference!);
                if (text.Length != 0) shared.Add(index, (text, row, column));
            }

            foreach (ExcelGridCell cell in cells) {
                ExcelGridFormula formula = cell.CellFormula!;
                (int row, int column) = ExcelA1.ParseCellRef(cell.Reference!);
                string text = formula.Text;
                bool member = formula.FormulaType == ExcelFormulaKind.Shared;
                if (member) {
                    if (formula.SharedIndex is not uint index || !shared.TryGetValue(index, out var master) || !MayNeedRewriting(master.Text)) continue;
                    // The rewritten formula depends on the cell, so the group is written as separate formulas.
                    text = sheet.TranslateSharedFormula(master.Text, row - master.Row, column - master.Column);
                    formula.FormulaType = null;
                    formula.Reference = null;
                    formula.SharedIndex = null;
                } else if (!MayNeedRewriting(text)) {
                    continue;
                }

                string rewritten = Rewrite(text, sheet, row, column);
                if (member || rewritten != text) formula.Text = rewritten;
            }

            ExcelPartRef part = ExcelPartRef.Worksheet(sheet);
            bool changed = false;
            foreach (OfficeXmlNode rule in part.Root.Child(Main, "dataValidations").Children(Main, "dataValidation").ToList()) {
                changed |= RewriteNode(rule.Child(Main, "formula1"), sheet) | RewriteNode(rule.Child(Main, "formula2"), sheet);
            }
            foreach (OfficeXmlNode format in part.Root.Children(Main, "conditionalFormatting").ToList()) {
                foreach (OfficeXmlNode rule in format.Children(Main, "cfRule").ToList()) {
                    foreach (OfficeXmlNode formula in rule.Children(Main, "formula").ToList()) changed |= RewriteNode(formula, sheet);
                }
            }
            if (changed) part.SaveRoot();
        }

        private void RewriteDefinedNames(ExcelDocument document) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(document);
            bool changed = false;
            foreach (OfficeXmlNode name in workbook.Root.Child(Main, "definedNames").Children(Main, "definedName").ToList()) {
                // A name that belongs to one worksheet may refer to its cells without naming it.
                ExcelSheet? scope = LegacyXlsDefinedNameWriter.WorksheetIndex(workbook.Root, _sheets, name) is uint index && index < _sheets.Length ? _sheets[index] : null;
                changed |= RewriteNode(name, scope);
            }
            if (changed) workbook.SaveRoot();
        }

        private bool RewriteNode(OfficeXmlNode formula, ExcelSheet? sheet) {
            if (formula.IsNone) return false;
            string text = formula.InnerText;
            if (!MayNeedRewriting(text)) return false;
            string rewritten = Rewrite(text, sheet, row: null, column: null);
            if (rewritten == text) return false;
            formula.SetInnerText(rewritten);
            return true;
        }

        private bool MayNeedRewriting(string formula) =>
            CallsArrayOperator(formula)
            || _tables.Count != 0 && (formula.IndexOf('[') >= 0 || _tables.Keys.Any(name => formula.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0));

        /// <summary>
        /// The formula with plain references, or the formula as it is when one of its references has no plain form. The writer
        /// then reports that formula and keeps its result.
        /// </summary>
        private string Rewrite(string formula, ExcelSheet? sheet, int? row, int? column) {
            try {
                bool resolved = true;
                string text = ExcelFormulaSyntaxTree.Parse(formula).RewriteStructuredReferences((name, selector) => {
                    ExcelTableInfo? table = name == null ? FindTable(sheet, row, column) : FindTable(name);
                    string? range = table == null ? null : ResolveTableReference(table, selector, sheet, row);
                    resolved &= range != null;
                    return range;
                });
                if (!resolved) return formula;
                // A table name on its own stands for all its data cells.
                text = ExcelFormulaSyntaxTree.Parse(text).RewriteNames(name => {
                    if (FindTable(name) is not { } table) return name;
                    string? range = ResolveTableReference(table, string.Empty, sheet, row);
                    resolved &= range != null;
                    return range;
                });
                return resolved && TryRewriteArrayOperators(text, sheet, row, column, out string result) ? result : formula;
            } catch (ArgumentException) {
                return formula;
            }
        }

        private ExcelTableInfo? FindTable(string name) => _tables.TryGetValue(name, out ExcelTableInfo? table) ? table : null;

        private ExcelTableInfo? FindTable(ExcelSheet? sheet, int? row, int? column) =>
            sheet == null || row == null ? null : _tables.Values.FirstOrDefault(table =>
                string.Equals(table.SheetName, sheet.Name, StringComparison.OrdinalIgnoreCase)
                && TryParseArea(table.Range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
                && row >= firstRow && row <= lastRow && column >= firstColumn && column <= lastColumn);

        private string? ResolveTableReference(ExcelTableInfo table, string selector, ExcelSheet? sheet, int? row) {
            if (!(sheet ?? _sheets[0]).TryResolveTableReferenceRange(table.DisplayName + selector, row, out _,
                out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) return null;
            string range = AbsoluteRange(firstRow, firstColumn, lastRow, lastColumn);
            return string.Equals(sheet?.Name, table.SheetName, StringComparison.OrdinalIgnoreCase) ? range
                : "'" + table.SheetName.Replace("'", "''") + "'!" + range;
        }

        /// <summary>
        /// Replaces the calls Excel stores for the <c>#</c> and <c>@</c> operators: a spill reference gives the cells the array
        /// fills, and an intersection the cell of its range in the row or column of the formula.
        /// </summary>
        private bool TryRewriteArrayOperators(string formula, ExcelSheet? sheet, int? row, int? column, out string result) {
            result = formula;
            if (!CallsArrayOperator(formula)) return true;
            var text = new StringBuilder(formula.Length);
            int offset = 0, copied = 0;
            foreach (ExcelFormulaSyntaxNode node in ExcelFormulaSyntaxTree.Parse(formula).Nodes) {
                int start = offset;
                offset += node.Text.Length;
                if (start < copied || node is not ExcelFormulaFunctionSyntax function) continue;
                bool spill = function.Name.Equals(SpillFunction, StringComparison.OrdinalIgnoreCase);
                if (!spill && !function.Name.Equals(IntersectionFunction, StringComparison.OrdinalIgnoreCase)) continue;
                int open = formula.IndexOf('(', start), close = open < 0 ? -1 : ExcelFormulaStorage.FindClosingParenthesis(formula, open);
                if (close < 0 || !TryRewriteArrayOperators(formula.Substring(open + 1, close - open - 1), sheet, row, column, out string operand)) return false;
                string? replacement = spill ? SpillRange(operand, sheet) : Intersection(operand, row, column);
                if (replacement == null) return false;
                text.Append(formula, copied, start - copied).Append(replacement);
                copied = close + 1;
            }
            result = text.Append(formula, copied, formula.Length - copied).ToString();
            return true;
        }

        private string? SpillRange(string anchor, ExcelSheet? sheet) {
            if (!ExcelReference.TryParse(anchor.Trim(), out ExcelReference? reference) || reference!.Kind != ExcelReferenceKind.Cell) return null;
            string? name = reference.IsQualified ? reference.Qualifier!.Trim('\'').Replace("''", "'") : sheet?.Name;
            if (name == null || !_spillRanges.TryGetValue((name.ToUpperInvariant(), reference.Start.Row, reference.Start.Column), out string? range)) return null;
            return Qualifier(anchor) + range;
        }

        private static string? Intersection(string operand, int? row, int? column) {
            if (!ExcelReference.TryParse(operand.Trim(), out ExcelReference? reference)) return null;
            if (reference!.Kind == ExcelReferenceKind.Cell) return operand;
            if (row is not int cellRow || column is not int cellColumn) return null;
            bool wholeRow = reference.Kind == ExcelReferenceKind.WholeRow, wholeColumn = reference.Kind == ExcelReferenceKind.WholeColumn;
            bool oneRow = !wholeColumn && reference.Start.Row == reference.End.Row;
            bool oneColumn = !wholeRow && reference.Start.Column == reference.End.Column;
            if (oneRow != oneColumn && !(oneColumn
                ? wholeColumn || cellRow >= reference.Start.Row && cellRow <= reference.End.Row
                : wholeRow || cellColumn >= reference.Start.Column && cellColumn <= reference.End.Column)) return null;
            if (!oneRow && !oneColumn) return null;
            // The part taken from the formula's own row or column moves with the formula; the other one is anchored as written.
            string columnText = oneColumn ? (reference.Start.ColumnAbsolute ? "$" : "") + ExcelA1.ColumnIndexToLetters(reference.Start.Column)
                : ExcelA1.ColumnIndexToLetters(cellColumn);
            int rowNumber = oneRow ? reference.Start.Row : cellRow;
            return Qualifier(operand) + columnText + (oneRow && reference.Start.RowAbsolute ? "$" : "")
                + rowNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private static bool TryParseArea(string reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) {
            if (ExcelA1.TryParseRange(reference, out firstRow, out firstColumn, out lastRow, out lastColumn)) return true;
            (firstRow, firstColumn) = ExcelA1.ParseCellRef(reference);
            (lastRow, lastColumn) = (firstRow, firstColumn);
            return firstRow > 0 && firstColumn > 0;
        }

        private static string Qualifier(string reference) {
            string text = reference.Trim();
            return text.Substring(0, text.LastIndexOf('!') + 1);
        }

        private static string AbsoluteRange(int firstRow, int firstColumn, int lastRow, int lastColumn) {
            string first = Cell(firstRow, firstColumn);
            return firstRow == lastRow && firstColumn == lastColumn ? first : first + ":" + Cell(lastRow, lastColumn);

            static string Cell(int row, int column) =>
                "$" + ExcelA1.ColumnIndexToLetters(column) + "$" + row.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private void RemoveTables(ExcelDocument document, ExcelSheet sheet) {
            ExcelTableInfo[] tables = _tables.Values.Distinct()
                .Where(table => string.Equals(table.SheetName, sheet.Name, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (tables.Length == 0) return;
            var customStyles = new List<string>();
            var oversized = new List<string>();
            foreach (ExcelTableInfo table in tables) {
                if (ExcelBuiltInTableStylePaletteResolver.TryCreate(document, table.StyleName, out ExcelBuiltInTableStylePalette? palette)
                    && TryParseArea(table.Range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    if (firstRow <= LegacyXlsWriter.Biff8MaxRows && firstColumn <= LegacyXlsWriter.Biff8MaxColumns
                        && !sheet.TryAddCells(firstRow, firstColumn, Math.Min(lastRow, LegacyXlsWriter.Biff8MaxRows),
                            Math.Min(lastColumn, LegacyXlsWriter.Biff8MaxColumns), ref _cellAllowance)) {
                        oversized.Add($"'{table.DisplayName}'");
                    }
                    sheet.ApplyTableVisual(new ExcelTableVisual(firstRow, firstColumn, lastRow, lastColumn, table.HasHeaderRow, table.TotalsRowShown,
                        table.FirstColumn, table.LastColumn, table.BandedRows, table.BandedColumns, palette));
                } else if (!string.IsNullOrWhiteSpace(table.StyleName)) {
                    customStyles.Add($"'{table.StyleName}'");
                }
                sheet.RemoveTable(table.DisplayName);
            }

            string message = $"The .xls format has no tables, so worksheet '{sheet.Name}' gets plain cells in place of {string.Join(", ", tables.Select(table => $"'{table.DisplayName}'"))}. "
                + "They keep the look and values, and formulas refer to them by cell range. Filter buttons and automatic growth are gone.";
            if (customStyles.Count != 0) message += $" The look of the custom table style {string.Join(", ", customStyles.Distinct())} is left out.";
            if (oversized.Count != 0) message += $" Missing cells in {string.Join(", ", oversized)} stay without the look, because the range is far larger than the data.";
            LegacyXlsWriter.ApproximateOrRefuse(LegacyXlsWritePreflight.Codes.Table, sheet, message);
        }
    }
}
