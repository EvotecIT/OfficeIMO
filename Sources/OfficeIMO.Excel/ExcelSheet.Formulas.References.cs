using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool TryParseCellReference(string reference, out int row, out int column) {
            row = 0;
            column = 0;
            try {
                var cellRef = ExcelA1.ParseCellRef(reference.Replace("$", string.Empty));
                row = cellRef.Row;
                column = cellRef.Col;
                return row > 0 && column > 0 && row <= ExcelA1.MaxRows && column <= ExcelA1.MaxColumns;
            } catch (ArgumentException) {
                return false;
            }
        }

        private bool TryResolveNumericOperand(string token, out double value) {
            token = token.Trim();
            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out value) && IsFinite(value)) {
                return true;
            }

            if (!TryParseQualifiedFormulaCellReference(token, out ExcelSheet sheet, out int row, out int column)
                && (!TryResolveFormulaRangeReference(token, out sheet, out row, out column, out int r2, out int c2)
                    || row != r2
                    || column != c2)) {
                return false;
            }

            var argument = NormalizeLookupResult(ResolveFormulaDependency(sheet, row, column));
            if (argument.Number.HasValue) {
                value = argument.Number.Value;
                return true;
            }

            return false;
        }

        private bool TryParseQualifiedFormulaCellReference(string token, out ExcelSheet sheet, out int row, out int column) {
            return TryParseQualifiedFormulaCellReference(token, null, out sheet, out row, out column);
        }

        private bool TryResolveFormulaReferenceArgument(string token, out ExcelSheet sheet, out int row, out int column) {
            if (TryParseQualifiedFormulaCellReference(token, out sheet, out row, out column)) {
                return true;
            }

            if (TryResolveFormulaRangeReference(token, out sheet, out row, out column, out int endRow, out int endColumn)
                && row == endRow
                && column == endColumn) {
                return true;
            }

            sheet = this;
            row = 0;
            column = 0;
            return false;
        }

        private bool TryEvaluateSingleReferenceFormulaValue(string formula, out FormulaArgumentValue value) {
            string token = formula.Trim();
            if (token.StartsWith("=", StringComparison.Ordinal)) {
                token = token.Substring(1).Trim();
            }

            if (!TryResolveFormulaReferenceArgument(token, out ExcelSheet sheet, out int row, out int column)) {
                // A recognized table selector can be invalid even when it is the entire expression.
                if (_formulaReferenceError.IsError && TryParseStructuredTableReference(token, out _, out _)) {
                    value = _formulaReferenceError;
                    return true;
                }
                value = default;
                return false;
            }

            value = ResolveFormulaDependency(sheet, row, column);
            return !value.IsUnresolvedFormula;
        }

        private bool TryParseQualifiedFormulaCellReference(string token, ExcelSheet? defaultSheet, out ExcelSheet sheet, out int row, out int column) {
            sheet = this;
            row = 0;
            column = 0;

            FormulaReferenceSyntax syntax = GetFormulaReferenceSyntax(token);
            // Text that is no cell address needs no sheet: a nested call such as INDEX(Rates!B1:B8,MATCH(B2,Rates!A1:A8,0))
            // splits at its last '!' into a qualifier no sheet has, and looking that up scans the workbook's sheets.
            if (!syntax.Split
                || syntax.CellRow <= 0
                || syntax.CellColumn <= 0
                || syntax.CellRow > ExcelA1.MaxRows
                || syntax.CellColumn > ExcelA1.MaxColumns) {
                return false;
            }

            if (syntax.SheetName != null) {
                if (!TryGetFormulaReferenceSheet(syntax.SheetName, out sheet)) {
                    return false;
                }
            } else if (defaultSheet != null) {
                sheet = defaultSheet;
            }

            row = syntax.CellRow;
            column = syntax.CellColumn;
            return sheet.CanReadCells(row, column, row, column);
        }

        private bool TryParseQualifiedFormulaRange(string token, out ExcelSheet sheet, out int r1, out int c1, out int r2, out int c2) {
            return TryParseQualifiedFormulaRange(token, null, out sheet, out r1, out c1, out r2, out c2);
        }

        private bool TryParseQualifiedFormulaRange(string token, ExcelSheet? defaultSheet, out ExcelSheet sheet, out int r1, out int c1, out int r2, out int c2) {
            sheet = this;
            r1 = 0;
            c1 = 0;
            r2 = 0;
            c2 = 0;

            FormulaReferenceSyntax syntax = GetFormulaReferenceSyntax(token);
            if (!syntax.Split || !syntax.IsRange) {
                return false;
            }

            if (syntax.SheetName != null) {
                if (!TryGetFormulaReferenceSheet(syntax.SheetName, out sheet)) {
                    return false;
                }
            } else if (defaultSheet != null) {
                sheet = defaultSheet;
            }

            r1 = syntax.R1;
            c1 = syntax.C1;
            r2 = syntax.R2;
            c2 = syntax.C2;
            return sheet.CanReadCells(r1, c1, r2, c2);
        }

        /// <summary>
        /// The sheet qualifier and coordinates a reference token spells; it depends on the text alone. A token of a
        /// formula shape (see <see cref="ExcelFormulaShape"/>) spells offsets from the evaluating cell instead, and
        /// <see cref="Anchor"/> gives the coordinates they reach from one cell.
        /// </summary>
        internal readonly struct FormulaReferenceSyntax {
            internal FormulaReferenceSyntax(string token) {
                Split = TrySplitQualifiedReference(token, out string? sheetName, out string reference);
                SheetName = sheetName;
                CellRow = CellColumn = R1 = C1 = R2 = C2 = 0;
                IsRange = false;
                IsShape = IsShapeRange = false;
                ShapeFirst = ShapeSecond = default;
                if (!Split) return;
                if (ExcelFormulaShape.IsShapeReference(reference)) {
                    // Text that only starts like a shape token reaches no cell, as A1 text that is no reference.
                    IsShape = ExcelFormulaShape.TryDecode(reference, out ShapeFirst, out ShapeSecond, out IsShapeRange);
                    return;
                }
                string unanchored = reference.IndexOf('$') >= 0 ? reference.Replace("$", string.Empty) : reference;
                (CellRow, CellColumn) = ExcelA1.ParseCellRef(unanchored);
                IsRange = ExcelA1.TryParseRange(unanchored, out R1, out C1, out R2, out C2);
            }

            private FormulaReferenceSyntax(string? sheetName, int cellRow, int cellColumn, bool isRange, int r1, int c1, int r2, int c2) {
                Split = true;
                SheetName = sheetName;
                CellRow = cellRow;
                CellColumn = cellColumn;
                IsRange = isRange;
                R1 = r1;
                C1 = c1;
                R2 = r2;
                C2 = c2;
                IsShape = IsShapeRange = false;
                ShapeFirst = ShapeSecond = default;
            }

            internal readonly bool Split;
            internal readonly string? SheetName;
            internal readonly int CellRow, CellColumn;
            internal readonly bool IsRange;
            internal readonly int R1, C1, R2, C2;
            internal readonly bool IsShape, IsShapeRange;
            internal readonly ExcelFormulaShape.ShapeCorner ShapeFirst, ShapeSecond;

            /// <summary>
            /// The coordinates a shape token reaches from the cell at <paramref name="row"/>, <paramref name="column"/>,
            /// read as ExcelA1 reads the A1 text of the same reference: a cell gives its position, a range its normalized
            /// bounds, and a position outside the sheet gives none. Any other token is returned as it is.
            /// </summary>
            internal FormulaReferenceSyntax Anchor(int row, int column) {
                if (!IsShape) return this;
                if (!ShapeFirst.TryResolve(row, column, out int r1, out int c1)) return new FormulaReferenceSyntax(SheetName, 0, 0, false, 0, 0, 0, 0);
                if (!IsShapeRange) return new FormulaReferenceSyntax(SheetName, r1, c1, false, 0, 0, 0, 0);
                if (!ShapeSecond.TryResolve(row, column, out int r2, out int c2)) return new FormulaReferenceSyntax(SheetName, 0, 0, false, 0, 0, 0, 0);
                if (c1 > c2) (c1, c2) = (c2, c1);
                if (r1 > r2) (r1, r2) = (r2, r1);
                return new FormulaReferenceSyntax(SheetName, 0, 0, true, r1, c1, r2, c2);
            }
        }

        /// <summary>
        /// Parses a reference token once. A calculation pass keeps every token in the workbook's syntax cache, so later
        /// passes reuse it; outside a pass a qualified or absolute token is kept for the current context only. A shape
        /// token is resolved against the cell being evaluated.
        /// </summary>
        private FormulaReferenceSyntax GetFormulaReferenceSyntax(string token) {
            FormulaReferenceSyntax syntax = GetFormulaReferenceTextSyntax(token);
            return syntax.IsShape ? syntax.Anchor(_formulaShapeRow, _formulaShapeColumn) : syntax;
        }

        private FormulaReferenceSyntax GetFormulaReferenceTextSyntax(string token) {
            if (ExcelFormulaSyntaxCache.Current is ExcelFormulaSyntaxCache cache) {
                return (cache.Get(token).Reference ??= new(new FormulaReferenceSyntax(token))).Value;
            }
            if (_formulaCalculationContext is not { IsDisposed: false } context
                || (token.IndexOf('!') < 0 && token.IndexOf('$') < 0)) {
                return new FormulaReferenceSyntax(token);
            }
            if (!context.ReferenceSyntax.TryGetValue(token, out FormulaReferenceSyntax syntax)) {
                syntax = new FormulaReferenceSyntax(token);
                if (context.ReferenceSyntax.Count < 65536) context.ReferenceSyntax.Add(token, syntax);
            }
            return syntax;
        }

        private bool TryParseQualifiedFormulaWholeRange(
            string token,
            ExcelSheet? defaultSheet,
            out ExcelSheet sheet,
            out int r1,
            out int c1,
            out int r2,
            out int c2,
            out string address) {
            sheet = this;
            r1 = c1 = r2 = c2 = 0;
            address = string.Empty;
            if (!TrySplitQualifiedReference(token, out string? sheetName, out string reference)) {
                return false;
            }

            if (sheetName != null) {
                if (!TryGetFormulaReferenceSheet(sheetName, out sheet)) {
                    return false;
                }
            } else if (defaultSheet != null) {
                sheet = defaultSheet;
            }

            if (ExcelA1.TryParseWholeColumnRange(reference, out c1, out c2)) {
                r1 = 1;
                r2 = ExcelA1.MaxRows;
                address = ExcelA1.ColumnIndexToLetters(c1) + ":" + ExcelA1.ColumnIndexToLetters(c2);
                return sheet.CanReadCells(r1, c1, r2, c2);
            }

            if (ExcelA1.TryParseWholeRowRange(reference, out r1, out r2)) {
                c1 = 1;
                c2 = ExcelA1.MaxColumns;
                address = r1.ToString(CultureInfo.InvariantCulture) + ":" + r2.ToString(CultureInfo.InvariantCulture);
                return sheet.CanReadCells(r1, c1, r2, c2);
            }

            return false;
        }

        private bool TryResolveFormulaRangeReference(string token, out ExcelSheet sheet, out int r1, out int c1, out int r2, out int c2,
            bool allowOperators = true) {
            int? currentRow = null;
            if (_formulaEvaluationCellReference != null
                && TryParseCellReference(_formulaEvaluationCellReference, out int evaluationRow, out _)) {
                currentRow = evaluationRow;
            }

            return TryResolveFormulaRangeReference(token, currentRow, out sheet, out r1, out c1, out r2, out c2, allowOperators: allowOperators);
        }

        private bool TryResolveFormulaRangeReference(
            string token,
            int? currentRow,
            out ExcelSheet sheet,
            out int r1,
            out int c1,
            out int r2,
            out int c2,
            bool allowLexicalBinding = true,
            bool allowWholeRange = true,
            bool allowOperators = true) {
            if (allowLexicalBinding && _formulaLexicalScope != null && TryGetLexicalValue(token, out FormulaLexicalValue lexical)) {
                (sheet, r1, c1, r2, c2) = lexical.Reference ?? (this, 0, 0, 0, 0);
                return lexical.Reference.HasValue;
            }
            if (TryGetSpillAnchorOperand(token, out string anchor)) {
                r1 = c1 = r2 = c2 = 0;
                if (!TryResolveSpillReference(anchor, out sheet, out DynamicArrayPlan plan, out FormulaArgumentValue spillError)) {
                    if (spillError.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = spillError;
                    return false;
                }
                r1 = plan.Top;
                c1 = plan.Left;
                r2 = plan.Bottom;
                c2 = plan.Right;
                return true;
            }
            ExcelFormulaExpressionParser.TryParseFunctionCall(token, out ExcelFormulaFunctionCallSyntax? call);
            if (call != null
                && (call.Name.Equals("OFFSET", StringComparison.OrdinalIgnoreCase)
                    || call.Name.Equals("INDIRECT", StringComparison.OrdinalIgnoreCase)
                    || call.Name.Equals("INDEX", StringComparison.OrdinalIgnoreCase))) {
                if (call.Name.Equals("INDIRECT", StringComparison.OrdinalIgnoreCase)) {
                    bool named = TryResolveIndirectRange(call.Arguments, currentRow, out sheet, out r1, out c1, out r2, out c2,
                        out FormulaArgumentValue indirectError);
                    if (named && indirectError.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = indirectError;
                    return named && !indirectError.IsError;
                }
                if (call.Name.Equals("INDEX", StringComparison.OrdinalIgnoreCase)) {
                    bool selected = TryResolveIndexRange(call.Arguments, currentRow, out sheet, out r1, out c1, out r2, out c2,
                        out FormulaArgumentValue indexError);
                    if (selected && indexError.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = indexError;
                    return selected && !indexError.IsError;
                }
                bool resolved = TryResolveOffsetRange(call.Arguments, currentRow, out sheet, out r1, out c1, out r2, out c2,
                    out FormulaArgumentValue error);
                if (resolved && error.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = error;
                return resolved && !error.IsError;
            }
            if (call != null && IsTrimRangeFunction(GetArrayFunctionName(call.Name))
                && TryResolveTrimmedReferenceCall(call, out TrimSource trimmed, out FormulaArgumentValue trimError)) {
                sheet = trimmed.Sheet ?? this;
                r1 = trimmed.Top; c1 = trimmed.Left; r2 = trimmed.Bottom; c2 = trimmed.Right;
                if (trimError.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = trimError;
                return !trimError.IsError;
            }

            if (TryParseQualifiedFormulaRange(token, out sheet, out r1, out c1, out r2, out c2)) {
                return true;
            }

            if (TryParseQualifiedFormulaCellReference(token, out sheet, out r1, out c1)) {
                r2 = r1;
                c2 = c1;
                return true;
            }

            if (allowWholeRange && token.IndexOf(':') >= 0
                && TryParseQualifiedFormulaWholeRange(token, null, out sheet, out r1, out c1, out r2, out c2, out _)) {
                return true;
            }

            if (TryResolveTableReferenceRange(token, currentRow, out sheet, out r1, out c1, out r2, out c2)) {
                return true;
            }

            if (TryResolveUnqualifiedTableReferenceRange(token, currentRow, out sheet, out r1, out c1, out r2, out c2)) {
                return true;
            }

            return TryResolveDefinedNameRange(token, currentRow, out sheet, out r1, out c1, out r2, out c2)
                || allowOperators && TryResolveOperatorRange(token, out sheet, out r1, out c1, out r2, out c2);
        }

        internal bool TryResolveTableReferenceRange(
            string token,
            int? currentRow,
            out ExcelSheet sheet,
            out int r1,
            out int c1,
            out int r2,
            out int c2) {
            sheet = this;
            r1 = 0;
            c1 = 0;
            r2 = 0;
            c2 = 0;

            if (!TryParseStructuredTableReference(token, out string tableName, out var sections)) {
                return false;
            }

            if (!TryFindFormulaTable(tableName, out ExcelFormulaSheetEntry sheetElement, out ExcelFormulaTable table)) {
                return false;
            }

            sheet = string.Equals(Name, sheetElement.Name, StringComparison.OrdinalIgnoreCase)
                ? this
                : CreateFormulaReferenceSheet(sheetElement);
            if (TryResolveTableReferenceRange(table, sections, currentRow, out r1, out c1, out r2, out c2)) return true;
            if (!_formulaReferenceError.IsError) {
                _formulaReferenceError = FormulaArgumentValue.Error(string.Equals(sections.Area, "#This Row",
                    StringComparison.OrdinalIgnoreCase) ? "#VALUE!" : "#REF!");
            }
            return false;
        }

        private readonly struct FormulaStructuredTableReference {
            internal FormulaStructuredTableReference(
                string area,
                string? firstColumn,
                string? lastColumn,
                string? additionalArea = null) {
                Area = area;
                FirstColumn = firstColumn;
                LastColumn = lastColumn;
                AdditionalArea = additionalArea;
            }

            internal string Area { get; }
            internal string? FirstColumn { get; }
            internal string? LastColumn { get; }
            internal string? AdditionalArea { get; }
        }

        private static bool TryParseStructuredTableReference(
            string token,
            out string tableName,
            out FormulaStructuredTableReference reference) {
            string value = token.Trim();
            tableName = string.Empty;
            reference = default;
            if (value.Length == 0) {
                return false;
            }

            int bracketStart = value.IndexOf('[');
            tableName = bracketStart < 0 ? value : value.Substring(0, bracketStart);
            if (!IsFormulaDefinedNameToken(tableName)) {
                return false;
            }

            if (bracketStart < 0) {
                reference = new FormulaStructuredTableReference("#Data", null, null);
                return true;
            }

            string specifier = value.Substring(bracketStart);
            if (specifier.Length < 2 || specifier[0] != '[' || specifier[specifier.Length - 1] != ']') {
                return false;
            }

            string content = specifier.Substring(1, specifier.Length - 2);
            if (content.Length == 0) {
                reference = new FormulaStructuredTableReference("#Data", null, null);
                return true;
            }

            if (content[0] == '@') {
                return TryParseStructuredCurrentRowColumns(CurrentRowColumnText(content), out reference);
            }

            if (content[0] != '[') {
                if (ContainsUnescapedStructuredReferenceBracket(content)) {
                    return false;
                }

                reference = IsStructuredTableAreaSpecifier(content)
                    ? new FormulaStructuredTableReference(content, null, null)
                    : new FormulaStructuredTableReference("#Data", content, content);
                return true;
            }

            if (!TryParseStructuredTableSectionSequence(content, out List<string> sections, out List<char> separators)) {
                return false;
            }

            if (sections.Count == 1) {
                string section = sections[0];
                reference = IsStructuredTableAreaSpecifier(section)
                    ? new FormulaStructuredTableReference(section, null, null)
                    : new FormulaStructuredTableReference("#Data", section, section);
                return true;
            }

            if (!IsStructuredTableAreaSpecifier(sections[0])) {
                if (sections.Count != 2 || separators[0] != ':') {
                    return false;
                }

                reference = new FormulaStructuredTableReference("#Data", sections[0], sections[1]);
                return true;
            }

            string area = sections[0];
            string? additionalArea = null;
            int areaCount = 1;
            if (sections.Count > 1 && IsStructuredTableAreaSpecifier(sections[1])) {
                if (separators[0] != ',' || !IsSupportedStructuredTableAreaCombination(area, sections[1])) {
                    return false;
                }

                additionalArea = sections[1];
                areaCount = 2;
            }

            int columnCount = sections.Count - areaCount;
            if (columnCount == 0) {
                reference = new FormulaStructuredTableReference(area, null, null, additionalArea);
                return true;
            }

            if (separators[areaCount - 1] != ',') {
                return false;
            }

            string firstColumn = sections[areaCount];
            if (columnCount == 1) {
                reference = new FormulaStructuredTableReference(area, firstColumn, firstColumn, additionalArea);
                return true;
            }

            if (columnCount == 2 && separators[areaCount] == ':') {
                reference = new FormulaStructuredTableReference(
                    area,
                    firstColumn,
                    sections[areaCount + 1],
                    additionalArea);
                return true;
            }

            return false;
        }

        private static bool IsSupportedStructuredTableAreaCombination(string first, string second) {
            return (string.Equals(first, "#Headers", StringComparison.OrdinalIgnoreCase)
                    && string.Equals(second, "#Data", StringComparison.OrdinalIgnoreCase))
                || (string.Equals(first, "#Data", StringComparison.OrdinalIgnoreCase)
                    && string.Equals(second, "#Totals", StringComparison.OrdinalIgnoreCase));
        }

        private static string CurrentRowColumnText(string content) {
            // Spaces belong to bare column names. Only trim around a nested bracketed section.
            string columns = content.Substring(1);
            return columns.TrimStart().StartsWith("[", StringComparison.Ordinal) ? columns.Trim() : columns;
        }

        private static bool TryParseStructuredCurrentRowColumns(
            string value,
            out FormulaStructuredTableReference reference) {
            reference = default;
            if (value.Length == 0) {
                return false;
            }

            if (value[0] != '[') {
                if (ContainsUnescapedStructuredReferenceBracket(value)) {
                    return false;
                }

                reference = new FormulaStructuredTableReference("#This Row", value, value);
                return true;
            }

            if (!TryParseStructuredTableSectionSequence(value, out List<string> sections, out List<char> separators)) {
                return false;
            }

            if (sections.Count == 1) {
                reference = new FormulaStructuredTableReference("#This Row", sections[0], sections[0]);
                return true;
            }

            if (sections.Count == 2 && separators[0] == ':') {
                reference = new FormulaStructuredTableReference("#This Row", sections[0], sections[1]);
                return true;
            }

            return false;
        }

        private static bool TryParseStructuredTableSectionSequence(
            string value,
            out List<string> sections,
            out List<char> separators) {
            sections = new List<string>();
            separators = new List<char>();
            int index = 0;
            while (index < value.Length) {
                while (index < value.Length && char.IsWhiteSpace(value[index])) {
                    index++;
                }
                if (index == value.Length) {
                    return sections.Count > 0 && separators.Count == sections.Count - 1;
                }

                if (value[index] != '[') {
                    return false;
                }

                int end = FindUnescapedStructuredReferenceBracket(value, index + 1, ']');
                if (end < 0) {
                    return false;
                }

                string section = value.Substring(index + 1, end - index - 1);
                if (section.Length == 0 || ContainsUnescapedStructuredReferenceBracket(section)) {
                    return false;
                }

                sections.Add(section);
                index = end + 1;
                while (index < value.Length && char.IsWhiteSpace(value[index])) {
                    index++;
                }
                if (index == value.Length) {
                    return separators.Count == sections.Count - 1;
                }

                if (value[index] != ',' && value[index] != ':') {
                    return false;
                }

                separators.Add(value[index]);
                index++;
            }

            return sections.Count > 0 && separators.Count == sections.Count - 1;
        }

        private static bool ContainsUnescapedStructuredReferenceBracket(string value) {
            return FindUnescapedStructuredReferenceBracket(value, 0, '[') >= 0
                || FindUnescapedStructuredReferenceBracket(value, 0, ']') >= 0;
        }

        private static int FindUnescapedStructuredReferenceBracket(string value, int start, char bracket) {
            for (int index = start; index < value.Length; index++) {
                if (value[index] == bracket && !IsEscapedStructuredReferenceBracket(value, index)) {
                    return index;
                }
            }
            return -1;
        }

        private static bool TryResolveTableReferenceRange(
            ExcelFormulaTable table,
            FormulaStructuredTableReference reference,
            int? currentRow,
            out int r1,
            out int c1,
            out int r2,
            out int c2) {
            r1 = 0;
            c1 = 0;
            r2 = 0;
            c2 = 0;

            if (table.Reference == null
                || !ExcelA1.TryParseRange(table.Reference.Replace("$", string.Empty), out int tableR1, out int tableC1, out int tableR2, out int tableC2)) {
                return false;
            }

            uint headerRows = table.HeaderRowCount;
            uint totalsRows = table.TotalsRowCount;

            bool hasArea = TryResolveTableAreaRows(reference.Area, tableR1, tableR2, headerRows, totalsRows, currentRow, out r1, out r2);
            if (reference.AdditionalArea != null
                && TryResolveTableAreaRows(reference.AdditionalArea, tableR1, tableR2, headerRows, totalsRows,
                    currentRow, out int additionalR1, out int additionalR2)) {
                if (hasArea && additionalR1 > r2 + 1) return false;
                r1 = hasArea ? Math.Min(r1, additionalR1) : additionalR1;
                r2 = hasArea ? Math.Max(r2, additionalR2) : additionalR2;
                hasArea = true;
            }
            if (!hasArea) return false;

            c1 = tableC1;
            c2 = tableC2;
            if (!string.IsNullOrWhiteSpace(reference.FirstColumn)) {
                int firstOffset = ResolveTableColumnOffset(table, reference.FirstColumn!);
                int lastOffset = ResolveTableColumnOffset(table, reference.LastColumn ?? reference.FirstColumn!);
                if (firstOffset < 0 || lastOffset < firstOffset) {
                    return false;
                }

                c1 = tableC1 + firstOffset;
                c2 = tableC1 + lastOffset;
            }

            return r1 <= r2 && c1 <= c2;
        }

        private static bool TryResolveTableAreaRows(
            string area,
            int tableR1,
            int tableR2,
            uint headerRows,
            uint totalsRows,
            int? currentRow,
            out int r1,
            out int r2) {
            r1 = tableR1;
            r2 = tableR2;
            if (string.Equals(area, "#All", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            if (string.Equals(area, "#Headers", StringComparison.OrdinalIgnoreCase)) {
                if (headerRows == 0) {
                    return false;
                }

                r2 = tableR1 + (int)headerRows - 1;
                return r2 <= tableR2;
            }

            if (string.Equals(area, "#Totals", StringComparison.OrdinalIgnoreCase)) {
                if (totalsRows == 0) {
                    return false;
                }

                r1 = tableR2 - (int)totalsRows + 1;
                return r1 >= tableR1;
            }

            if (string.Equals(area, "#This Row", StringComparison.OrdinalIgnoreCase)) {
                int dataR1 = tableR1 + (int)headerRows;
                int dataR2 = tableR2 - (int)totalsRows;
                if (!currentRow.HasValue || currentRow.Value < dataR1 || currentRow.Value > dataR2) {
                    return false;
                }

                r1 = r2 = currentRow.Value;
                return true;
            }

            if (!string.Equals(area, "#Data", StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            r1 = tableR1 + (int)headerRows;
            r2 = tableR2 - (int)totalsRows;
            return r1 <= r2;
        }

        private static bool IsStructuredTableAreaSpecifier(string section) {
            return string.Equals(section, "#All", StringComparison.OrdinalIgnoreCase)
                || string.Equals(section, "#Data", StringComparison.OrdinalIgnoreCase)
                || string.Equals(section, "#Headers", StringComparison.OrdinalIgnoreCase)
                || string.Equals(section, "#Totals", StringComparison.OrdinalIgnoreCase)
                || string.Equals(section, "#This Row", StringComparison.OrdinalIgnoreCase);
        }

        private static int ResolveTableColumnOffset(ExcelFormulaTable table, string columnName) {
            string decodedColumnName = ExcelFormulaSyntaxTree.DecodeStructuredColumnName(columnName);
            int index = 0;
            foreach (string? tableColumnName in table.ColumnNames) {
                if (string.Equals(tableColumnName, decodedColumnName, StringComparison.OrdinalIgnoreCase)) {
                    return index;
                }

                index++;
            }

            return -1;
        }

        private bool TryGetFormulaReferenceSheet(string sheetName, out ExcelSheet sheet) {
            sheet = this;
            if (string.Equals(Name, sheetName, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            if (UsesSharedFormulaReferenceSheets() && _formulaCalculationContext!.ReferenceSheets.TryGetValue(sheetName, out ExcelSheet? cached)) {
                sheet = cached;
                return true;
            }

            return TryCreateFormulaReferenceSheet(sheetName, out sheet);
        }

        // Kept apart so the lookup's closure is allocated only when a sheet is not cached yet.
        private bool TryCreateFormulaReferenceSheet(string sheetName, out ExcelSheet sheet) {
            sheet = this;
            if (sheetName.Length > 0 && sheetName[0] == '[') return TryCreateLinkedSheet(sheetName, out sheet);
            ExcelFormulaSheetEntry? sheetElement = FindFormulaSheetEntry(sheetName);
            if (sheetElement == null) {
                return false;
            }

            sheet = CreateFormulaReferenceSheet(sheetElement);
            return true;
        }

        private bool UsesSharedFormulaReferenceSheets() =>
            _formulaCalculationContext is { IsDisposed: false } context
            && ReferenceEquals(_formulaEvaluationCache, context.Cache)
            && ReferenceEquals(_formulaEvaluationStack, context.Stack)
            && ReferenceEquals(_formulaEvaluationDepthFrames, context.DepthFrames)
            && ReferenceEquals(_formulaEvaluationGuardState, context.GuardState);

        /// <summary>
        /// Returns the sheet that resolves references for this calculation. A pass reuses one per sheet, which keeps
        /// its cell lookup position from one formula to the next; a fresh one would scan from the first row each time.
        /// </summary>
        private ExcelSheet CreateFormulaReferenceSheet(ExcelFormulaSheetEntry sheetElement) {
            FormulaCalculationContext? context = _formulaCalculationContext;
            bool shared = UsesSharedFormulaReferenceSheets();
            string? name = sheetElement.Name;
            if (shared && name != null && context!.ReferenceSheets.TryGetValue(name, out ExcelSheet? cached)) return cached;

            ExcelSheet sheet = CreateFormulaSheetWrapper(sheetElement);
            ShareFormulaEvaluation(sheet);
            if (shared && name != null) context!.ReferenceSheets[name] = sheet;
            return sheet;
        }

        private void ShareFormulaEvaluation(ExcelSheet sheet) {
            sheet._formulaEvaluationCache = _formulaEvaluationCache;
            sheet._formulaCalculationContext = _formulaCalculationContext;
            sheet._formulaEvaluationStack = _formulaEvaluationStack;
            sheet._formulaEvaluationDepthFrames = _formulaEvaluationDepthFrames;
            sheet._formulaEvaluationGuardState = _formulaEvaluationGuardState;
        }

        /// <summary>The sheet that reads the values stored for a sheet of a linked workbook, such as <c>[1]Sheet1</c>.</summary>
        private bool TryCreateLinkedSheet(string sheetName, out ExcelSheet sheet) {
            sheet = this;
            if (!_excelDocument.LinkedWorkbooks.TryGetSheet(sheetName, out ExcelLinkedSheetModel model)) return false;
            sheet = new ExcelSheet(_excelDocument, model);
            ShareFormulaEvaluation(sheet);
            if (UsesSharedFormulaReferenceSheets()) _formulaCalculationContext!.ReferenceSheets[sheetName] = sheet;
            return true;
        }

        private static bool TrySplitQualifiedReference(string token, out string? sheetName, out string reference) {
            string value = token.Trim();
            sheetName = null;
            reference = value;
            if (value.Length == 0) {
                return false;
            }

            int separator = value.LastIndexOf('!');
            if (separator < 0) {
                return true;
            }

            if (separator == 0 || separator == value.Length - 1) {
                return false;
            }

            sheetName = NormalizeFormulaSheetName(value.Substring(0, separator));
            reference = value.Substring(separator + 1).Trim();
            return !string.IsNullOrWhiteSpace(sheetName) && reference.Length > 0;
        }

        private static string NormalizeFormulaSheetName(string token) {
            string value = token.Trim();
            if (value.Length >= 2 && value[0] == '\'' && value[value.Length - 1] == '\'') {
                value = value.Substring(1, value.Length - 2).Replace("''", "'");
            }

            return value;
        }

        private FormulaArgumentValue ResolveFormulaDependency(ExcelSheet sheet, int row, int column) {
            NoteLinkedRead(sheet);
            FormulaArgumentValue value = sheet.ResolveCellArgument(row, column, this);
            if (value.IsUnevaluatedFormulaCache && _formulaEvaluationDepthFrames?.Count > 0)
                _formulaEvaluationDepthFrames.Peek().MarkUnevaluatedFormulaCache();
            return value;
        }

        private FormulaArgumentValue ResolveCellArgument(int row, int column, ExcelSheet? dependencyCaller = null) {
            if (_linkedSheet != null) return _linkedSheet.Read(row, column);
            var cell = new ExcelFormulaCell(FormulaModel.FindFormula(row, column));
            bool hasFormula = cell.HasFormula;
            bool unresolvedFormula = false;
            if (hasFormula && _formulaEvaluationCache != null) {
                if (TryEvaluateFormulaCellValue(cell, out FormulaArgumentValue formulaResult, dependencyCaller: dependencyCaller)) {
                    return formulaResult.AsReferencedValue();
                }
                if (IsNativeVolatileSpillCacheMarker(cell)
                    && TryResolveFixedArrayChild(row, column, out FormulaArgumentValue spillChild)) return spillChild.AsReferencedValue();

                if (_formulaEvaluationDepthFrames != null
                    && _formulaEvaluationDepthFrames.Count > 0
                    && _formulaEvaluationDepthFrames.Peek().DependencyGuardBlocked) {
                    return FormulaArgumentValue.UnresolvedFormula();
                }

                unresolvedFormula = true;
            }

            bool unevaluatedFormulaCache = unresolvedFormula
                || (hasFormula && _formulaEvaluationCache == null);
            return ResolveFormulaArgumentSnapshot(row, column, unresolvedFormula,
                !hasFormula, unevaluatedFormulaCache);
        }

        // Keep snapshot decoding and array-child lookup out of the recursive
        // formula dependency frame. Their locals are needed only at a leaf.
        private FormulaArgumentValue ResolveFormulaArgumentSnapshot(int row, int column, bool unresolvedFormula,
            bool withoutFormula, bool unevaluatedFormulaCache) {
            if (withoutFormula && _formulaEvaluationCache != null
                && TryResolveFixedArrayChild(row, column, out FormulaArgumentValue arrayValue)) return arrayValue.AsReferencedValue();
            if (withoutFormula && TryResolvePlainNumberCell(row, column, out FormulaArgumentValue plainNumber)) return plainNumber;
            var value = GetFormulaValueSnapshot(row, column);
            if (value.HasFormula && value.CachedText == null) s_missingResultsRead++;
            if (unresolvedFormula && value.Value == null && string.IsNullOrEmpty(value.CachedText)) {
                return FormulaArgumentValue.UnresolvedFormula();
            }

            if (unresolvedFormula
                && _formulaEvaluationDepthFrames != null
                && _formulaEvaluationDepthFrames.Count > 0) {
                _formulaEvaluationDepthFrames.Peek().IncludeChild(1);
            }

            ExcelCellValueType? cachedType = value.HasFormula ? GetFormulaCell(row, column).ValueType : null;
            if (value.Kind == ExcelCellDataKind.Error
                || cachedType == ExcelCellValueType.Error) {
                FormulaArgumentValue error = FormulaArgumentValue.Error(value.CachedText ?? value.Value?.ToString() ?? "#VALUE!");
                return unevaluatedFormulaCache ? error.WithUnevaluatedFormulaCache() : error;
            }

            ExcelCellDataKind sourceKind = value.Kind == ExcelCellDataKind.Formula
                ? value.Value is bool ? ExcelCellDataKind.Boolean
                    : value.Value is double ? ExcelCellDataKind.Number
                    : value.Value != null ? ExcelCellDataKind.Text : ExcelCellDataKind.Blank
                : value.Kind;
            if (value.Kind == ExcelCellDataKind.Text
                || cachedType == ExcelCellValueType.String
                || cachedType == ExcelCellValueType.SharedString
                || cachedType == ExcelCellValueType.InlineString) {
                return new FormulaArgumentValue(null, value.Value?.ToString() ?? string.Empty,
                    sourceCellKind: sourceKind, isUnevaluatedFormulaCache: unevaluatedFormulaCache);
            }

            if (value.Value is bool boolean) {
                return new FormulaArgumentValue(boolean ? 1 : 0, boolean ? "1" : "0", isBoolean: true,
                    sourceCellKind: sourceKind, isUnevaluatedFormulaCache: unevaluatedFormulaCache);
            }

            if (TryParseFormulaErrorLiteral(value.CachedText ?? value.Value?.ToString() ?? string.Empty, out string errorCode)) {
                FormulaArgumentValue error = FormulaArgumentValue.Error(errorCode);
                return unevaluatedFormulaCache ? error.WithUnevaluatedFormulaCache() : error;
            }

            if (value.Value is double d) {
                return new FormulaArgumentValue(d, value.CachedText, sourceCellKind: sourceKind, isUnevaluatedFormulaCache: unevaluatedFormulaCache);
            }

            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.CachedText, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)) {
                return new FormulaArgumentValue(parsed, value.CachedText, sourceCellKind: sourceKind, isUnevaluatedFormulaCache: unevaluatedFormulaCache);
            }

            return new FormulaArgumentValue(null, value.Value?.ToString(),
                sourceCellKind: sourceKind, isUnevaluatedFormulaCache: unevaluatedFormulaCache);
        }

        private static string? NormalizeFormulaCellReference(string? reference) {
            if (string.IsNullOrWhiteSpace(reference)) {
                return null;
            }

            if (IsCanonicalCellReference(reference!) && ExcelA1.TryParseCellReferenceFast(reference!, out _, out _)) {
                return reference;
            }

            var cellRef = ExcelA1.ParseCellRef(reference!.Trim().Replace("$", string.Empty));
            if (cellRef.Row <= 0
                || cellRef.Col <= 0
                || cellRef.Row > ExcelA1.MaxRows
                || cellRef.Col > ExcelA1.MaxColumns) {
                return null;
            }

            return ExcelA1.CellReference(cellRef.Row, cellRef.Col);
        }

        private static bool IsCanonicalCellReference(string reference) {
            int index = 0;
            while (index < reference.Length && reference[index] >= 'A' && reference[index] <= 'Z') index++;
            if (index == 0 || index == reference.Length || reference[index] == '0') return false;
            for (; index < reference.Length; index++) {
                if (reference[index] < '0' || reference[index] > '9') return false;
            }
            return true;
        }

        private long _formulaEvaluationKeyPass;
        private int _formulaEvaluationKeySheet;

        /// <summary>
        /// The evaluation-cache key of a cell on this sheet: the sheet's number in the current results, then the row
        /// and column. Sheets are numbered by name, ignoring case, so every wrapper of one sheet shares its keys.
        /// </summary>
        private long GetFormulaEvaluationCacheKey(string reference) {
            int sheet = GetFormulaEvaluationKeySheet();
            string? normalized = IsCanonicalCellReference(reference) ? reference : NormalizeFormulaCellReference(reference);
            int row = 0, column = 0;
            if (normalized != null) ExcelA1.TryParseCellReferenceFast(normalized, out row, out column);
            return FormulaEvaluationResults.Key(sheet, row, column);
        }

        private long GetFormulaEvaluationCacheKey(ExcelFormulaCell cell, string reference) => cell.Record is ExcelXmlFormulaCellRecord record
            ? FormulaEvaluationResults.Key(GetFormulaEvaluationKeySheet(), record.Row, record.Column) : GetFormulaEvaluationCacheKey(reference);

        // The XML model accepts only cells whose reference is the canonical one of their position.
        private static string? GetNormalizedReference(ExcelFormulaCell cell) =>
            cell.Record is ExcelXmlFormulaCellRecord record ? record.Reference : NormalizeFormulaCellReference(cell.Reference);

        private int GetFormulaEvaluationKeySheet() {
            FormulaEvaluationResults results = _formulaEvaluationCache
                ?? throw new InvalidOperationException("Formula evaluation keys belong to a calculation pass.");
            // The pass number, not the results themselves, so a sheet does not keep a finished pass's values alive.
            if (_formulaEvaluationKeyPass != results.Pass) {
                _formulaEvaluationKeySheet = results.GetSheetNumber(Name);
                _formulaEvaluationKeyPass = results.Pass;
            }
            return _formulaEvaluationKeySheet;
        }

        private static bool TryParseFormulaErrorLiteral(string token, out string errorCode) {
            string value = token.Trim();
            if (value.StartsWith("=", StringComparison.Ordinal)) {
                value = value.Substring(1).Trim();
            }
            // Every error literal starts with '#', so other operands skip the upper-casing below.
            if (value.Length == 0 || value[0] != '#') {
                errorCode = string.Empty;
                return false;
            }

            switch (value.ToUpperInvariant()) {
                case "#NULL!":
                    errorCode = "#NULL!";
                    return true;
                case "#DIV/0!":
                    errorCode = "#DIV/0!";
                    return true;
                case "#VALUE!":
                    errorCode = "#VALUE!";
                    return true;
                case "#REF!":
                    errorCode = "#REF!";
                    return true;
                case "#NAME?":
                    errorCode = "#NAME?";
                    return true;
                case "#NUM!":
                    errorCode = "#NUM!";
                    return true;
                case "#N/A":
                    errorCode = "#N/A";
                    return true;
                case "#GETTING_DATA":
                case "#CALC!":
                case "#SPILL!":
                    errorCode = value.ToUpperInvariant();
                    return true;
                default:
                    errorCode = string.Empty;
                    return false;
            }
        }

    }
}
