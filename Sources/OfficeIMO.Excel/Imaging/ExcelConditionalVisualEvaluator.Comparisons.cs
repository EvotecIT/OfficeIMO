using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    internal static partial class ExcelConditionalVisualEvaluator {
        private static readonly string[] ComparisonOperators = { ">=", "<=", "<>", "=", ">", "<" };

        private static void ReportUndecidedComparisons(ExcelSheet sheet, UndecidedRules undecided, List<OfficeDiagnostic> diagnostics) {
            foreach (ExcelConditionalFormat rule in undecided.Rules.Where(HasSupportedDifferentialFormat)) {
                bool cellIs = rule.Type == ExcelConditionalFormatType.CellIs;
                if (!cellIs && rule.Type != ExcelConditionalFormatType.Expression) continue;
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    cellIs ? ExcelImageExportDiagnosticCodes.ConditionalCellIsUnsupported : ExcelImageExportDiagnosticCodes.ConditionalFormulaUnsupported,
                    cellIs ? "Conditional formatting cell-is rule was not rendered for every cell because only comparisons with known values are supported."
                        : "Conditional formatting formula rule was not rendered for every cell because only simple comparisons with known values are supported.",
                    sheet.Name + "!" + rule.Range));
            }
        }

        /// <summary>The rules that could not be decided, each listed once, and the best priority of one for every cell.</summary>
        private sealed class UndecidedRules {
            private readonly Dictionary<string, int> _priorities = new(StringComparer.Ordinal);

            internal List<ExcelConditionalFormat> Rules { get; } = new();

            internal void Add(ExcelConditionalFormat rule, string key) {
                if (Rules.Count == 0 || !ReferenceEquals(Rules[Rules.Count - 1], rule)) Rules.Add(rule);
                if (!rule.DifferentialFillColor.HasValue && !rule.StopIfTrue) return;
                int priority = NormalizePriority(rule.Priority);
                if (!_priorities.TryGetValue(key, out int known) || priority < known) _priorities[key] = priority;
            }

            /// <summary>A fill is not known to come first when a rule before it could not be decided or was not read.</summary>
            internal void ClearUnsureFillPriorities(Dictionary<string, ExcelConditionalCellFormat> formats, bool rulesTruncated) {
                if (!rulesTruncated && _priorities.Count == 0) return;
                foreach (KeyValuePair<string, ExcelConditionalCellFormat> format in formats)
                    if (rulesTruncated || _priorities.TryGetValue(format.Key, out int priority) && priority < format.Value.FillPriority) format.Value.FillPriority = null;
            }
        }

        /// <summary>Finds the first comparison outside sheet names and texts, which can hold the same characters. -1 without one.</summary>
        private static int FindComparison(string expression, out string op) {
            char quote = '\0';
            for (int index = 0; index < expression.Length; index++) {
                char current = expression[index];
                if (quote != '\0') {
                    // A doubled quote closes and opens again.
                    if (current == quote) quote = '\0';
                } else if (current is '\'' or '"') {
                    quote = current;
                } else if (current is '<' or '>' or '=') {
                    op = ComparisonOperators.First(candidate => string.CompareOrdinal(expression, index, candidate, 0, candidate.Length) == 0);
                    return index;
                }
            }
            op = string.Empty;
            return -1;
        }

        private static string NormalizeCellReference(string reference, out bool absoluteColumn, out bool absoluteRow) {
            absoluteColumn = false;
            absoluteRow = false;
            if (string.IsNullOrWhiteSpace(reference)) {
                return string.Empty;
            }

            int index = 0;
            if (reference[index] == '$') {
                absoluteColumn = true;
                index++;
            }

            while (index < reference.Length && char.IsLetter(reference[index])) {
                index++;
            }

            if (index < reference.Length && reference[index] == '$') {
                absoluteRow = true;
            }

            return reference.Replace("$", string.Empty);
        }

        private static (int Row, int Column) GetReferenceListOrigin(string referenceList) {
            // The first part nearly always answers.
            for (int start = 0, end; start < referenceList.Length; start = end + 1) {
                end = referenceList.IndexOf(' ', start);
                if (end < 0) end = referenceList.Length;
                string token = StripSheetPrefix(referenceList.Substring(start, end - start)).Replace("$", string.Empty);
                if (ExcelA1.TryParseRange(token, out int firstRow, out int firstColumn, out _, out _)) {
                    return (firstRow, firstColumn);
                }

                if (ExcelA1.TryParseCellReferenceFast(token, out int row, out int column)) {
                    return (row, column);
                }
            }

            return (1, 1);
        }

        private static string NormalizeFormula(string formula) {
            string normalized = formula.Trim();
            return normalized.StartsWith("=", StringComparison.Ordinal) ? normalized.Substring(1).Trim() : normalized;
        }

        private enum RuleValueKind { Unknown, Error, Blank, Number, Text, Logical }

        /// <summary>What a comparison reads. A blank counts as zero beside a number, as empty text beside text and as FALSE beside a logical value. Numbers, text and logical values are listed in the order in which they compare.</summary>
        private readonly struct RuleValue {
            internal RuleValue(RuleValueKind kind, double number = 0D, string text = "") {
                Kind = kind;
                Number = number;
                Text = text;
            }

            internal RuleValueKind Kind { get; }

            internal double Number { get; }

            internal string Text { get; }

            /// <summary>Reads a value by the type that the cell stores, whatever its text looks like.</summary>
            internal static RuleValue Read(ExcelSheet sheet, int row, int column) {
                ExcelCellData data = sheet.GetCellValueSnapshot(row, column);
                switch (data.Kind == ExcelCellDataKind.Formula ? data.ResultKind : data.Kind) {
                    case ExcelCellDataKind.Blank:
                        return new RuleValue(RuleValueKind.Blank);
                    case ExcelCellDataKind.Error:
                        return new RuleValue(RuleValueKind.Error);
                    case ExcelCellDataKind.Boolean:
                        return new RuleValue(RuleValueKind.Logical, data.Value is true ? 1D : 0D);
                    case ExcelCellDataKind.Number when data.Value is double number:
                        return new RuleValue(RuleValueKind.Number, number);
                    case ExcelCellDataKind.Text:
                        // Only a cell of the date type stores its date as text.
                        return sheet.TryGetIsoDate(row, column, out _, out double serial)
                            ? new RuleValue(RuleValueKind.Number, serial)
                            : new RuleValue(RuleValueKind.Text, text: data.Value as string ?? string.Empty);
                    default:
                        return default;
                }
            }

            /// <summary>Compares as Excel does: logical values are greater than any text and text is greater than any number, and nothing holds for an error. Null when the answer is not known.</summary>
            internal static bool? Compare(RuleValue left, RuleValue right, string op) {
                if (left.Kind == RuleValueKind.Error || right.Kind == RuleValueKind.Error) return false;
                if (left.Kind == RuleValueKind.Unknown || right.Kind == RuleValueKind.Unknown) return null;
                RuleValueKind leftKind = left.Kind == RuleValueKind.Blank ? right.Kind : left.Kind;
                RuleValueKind rightKind = right.Kind == RuleValueKind.Blank ? leftKind : right.Kind;
                if (leftKind != rightKind) return CompareNumbers((double)leftKind, (double)rightKind, op);
                if (leftKind != RuleValueKind.Text) return CompareNumbers(left.Number, right.Number, op);
                bool equal = string.Equals(left.Text, right.Text, StringComparison.OrdinalIgnoreCase);
                // Which of two texts comes first depends on the language of the reader.
                return equal || op is "=" or "<>" ? CompareNumbers(equal ? 0D : 1D, 0D, op) : null;
            }

            private static bool CompareNumbers(double left, double right, string op) => op switch {
                ">" => left > right,
                "<" => left < right,
                ">=" => left >= right,
                "<=" => left <= right,
                "=" => Math.Abs(left - right) < 0.0000001D,
                _ => Math.Abs(left - right) >= 0.0000001D
            };
        }

        /// <summary>A value that is the same for every cell, or a cell reference whose sheet is looked up once for the whole rule.</summary>
        private sealed class RuleOperand {
            private RuleValue _constant;
            private ExcelSheet? _sheet;
            private int _row, _column, _originRow, _originColumn;
            private bool _absoluteRow, _absoluteColumn;

            internal static RuleOperand? Parse(ExcelSheet sheet, string ruleRange, string formula) {
                string normalized = NormalizeFormula(formula);
                if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double number))
                    return new RuleOperand { _constant = new RuleValue(RuleValueKind.Number, number) };
                if (TryReadTextOperand(normalized, out string? text)) return new RuleOperand { _constant = new RuleValue(RuleValueKind.Text, text: text!) };
                if (bool.TryParse(normalized, out bool logical)) return new RuleOperand { _constant = new RuleValue(RuleValueKind.Logical, logical ? 1D : 0D) };

                ExcelSheet? source = sheet;
                if (normalized.IndexOf('!') >= 0) {
                    if (!SheetNameLookup.TryParseSheetQualifiedReference(normalized, out string sheetName, out normalized, allowExternalWorkbookReferences: false)) return null;
                    if (!string.Equals(sheetName, sheet.Name, StringComparison.OrdinalIgnoreCase) && !sheet.Document.TryGetSheet(sheetName, out source)) return null;
                }
                normalized = NormalizeCellReference(normalized, out bool absoluteColumn, out bool absoluteRow);
                if (!ExcelA1.TryParseCellReferenceFast(normalized, out int row, out int column)) return null;
                // Every cell reads the same value through a fixed reference.
                if (absoluteRow && absoluteColumn) return new RuleOperand { _constant = RuleValue.Read(source!, row, column) };
                (int originRow, int originColumn) = GetReferenceListOrigin(ruleRange);
                return new RuleOperand {
                    _sheet = source, _row = row, _column = column, _absoluteRow = absoluteRow, _absoluteColumn = absoluteColumn,
                    _originRow = originRow, _originColumn = originColumn
                };
            }

            internal RuleValue Read(ExcelVisualCell cell) {
                if (_sheet == null) return _constant;
                int row = _absoluteRow ? _row : _row + cell.Row - _originRow;
                int column = _absoluteColumn ? _column : _column + cell.Column - _originColumn;
                return row < 1 || column < 1 || row > ExcelA1.MaxRows || column > ExcelA1.MaxColumns ? default : RuleValue.Read(_sheet, row, column);
            }
        }

        /// <summary>A cell value or formula rule, read once and then asked for every cell.</summary>
        private sealed class RuleComparison {
            private readonly ExcelSheet _sheet;
            private readonly ExcelConditionalFormat _rule;
            private readonly RuleOperand? _left, _second;
            private readonly RuleOperand _right;
            private readonly string _operator;

            private RuleComparison(ExcelSheet sheet, ExcelConditionalFormat rule, string op, RuleOperand? left, RuleOperand right, RuleOperand? second = null) {
                _sheet = sheet;
                _rule = rule;
                _operator = op;
                _left = left;
                _right = right;
                _second = second;
            }

            /// <summary>Null when the rule is no comparison that can be evaluated.</summary>
            internal static RuleComparison? Create(ExcelSheet sheet, ExcelConditionalFormat rule) {
                if (rule.Formulas.Count == 0) return null;
                if (rule.Type == ExcelConditionalFormatType.Expression) {
                    string expression = NormalizeFormula(rule.Formulas[0]);
                    int index = FindComparison(expression, out string op);
                    return index > 0 && RuleOperand.Parse(sheet, rule.Range, expression.Substring(0, index)) is { } left &&
                        RuleOperand.Parse(sheet, rule.Range, expression.Substring(index + op.Length)) is { } right ? new RuleComparison(sheet, rule, op, left, right) : null;
                }

                string? comparison = rule.Operator switch {
                    ExcelConditionalFormattingOperator.GreaterThan => ">",
                    ExcelConditionalFormattingOperator.LessThan => "<",
                    ExcelConditionalFormattingOperator.GreaterThanOrEqual or ExcelConditionalFormattingOperator.Between or ExcelConditionalFormattingOperator.NotBetween => ">=",
                    ExcelConditionalFormattingOperator.LessThanOrEqual => "<=",
                    ExcelConditionalFormattingOperator.Equal => "=",
                    ExcelConditionalFormattingOperator.NotEqual => "<>",
                    _ => null
                };
                if (comparison == null || RuleOperand.Parse(sheet, rule.Range, rule.Formulas[0]) is not { } first) return null;
                if (rule.Operator is not (ExcelConditionalFormattingOperator.Between or ExcelConditionalFormattingOperator.NotBetween)) return new RuleComparison(sheet, rule, comparison, null, first);
                return rule.Formulas.Count > 1 && RuleOperand.Parse(sheet, rule.Range, rule.Formulas[1]) is { } second
                    ? new RuleComparison(sheet, rule, comparison, null, first, second) : null;
            }

            /// <summary>Whether the rule applies to the cell; null when a value it needs is not known.</summary>
            internal bool? Holds(ExcelVisualCell cell) {
                RuleValue value = _left != null ? _left.Read(cell) : RuleValue.Read(_sheet, cell.Row, cell.Column);
                RuleValue first = _right.Read(cell);
                if (_second == null) return RuleValue.Compare(value, first, _operator);

                RuleValue second = _second.Read(cell);
                if (value.Kind == RuleValueKind.Error || first.Kind == RuleValueKind.Error || second.Kind == RuleValueKind.Error) return false;
                if (first.Kind is not (RuleValueKind.Number or RuleValueKind.Blank) || second.Kind is not (RuleValueKind.Number or RuleValueKind.Blank)) return null;
                bool swap = first.Number > second.Number;
                bool? above = RuleValue.Compare(value, swap ? second : first, ">="), below = RuleValue.Compare(value, swap ? first : second, "<=");
                return above == null || below == null ? null : (above.Value && below.Value) == (_rule.Operator == ExcelConditionalFormattingOperator.Between);
            }
        }
    }
}
