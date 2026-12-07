using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsRegexTextFunction(string function) => function is "REGEXTEST" or "REGEXEXTRACT" or "REGEXREPLACE";

        private static bool TryParseRegexArguments(string function, string arguments, out IReadOnlyList<string> tokens) {
            tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            int required = function == "REGEXREPLACE" ? 3 : 2;
            int maximum = function == "REGEXTEST" ? 3 : required + 2;
            if (tokens.Count < required || tokens.Count > maximum) return false;
            for (int i = 0; i < required; i++)
                if (string.IsNullOrWhiteSpace(tokens[i])) return false;
            return true;
        }

        private bool TryEvaluateRegexTextScalar(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            if (!TryParseRegexArguments(function, arguments, out IReadOnlyList<string> tokens)) return false;
            var input = new FormulaArgumentValue[tokens.Count];
            for (int i = 0; i < input.Length; i++) {
                if (string.IsNullOrWhiteSpace(tokens[i])) continue;
                if (!TryResolveFormulaArgument(tokens[i], out input[i]) || input[i].IsUnresolvedFormula) return false;
            }
            return TryEvaluateRegexTextElement(function, input, out result, out _, expand: false);
        }

        private bool TryEvaluateRegexTextArray(string function, string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            if (!TryParseRegexArguments(function, arguments, out IReadOnlyList<string> tokens)) return false;
            var inputs = new FormulaArrayValue?[tokens.Count];
            int rows = 1, columns = 1;
            bool scalar = true;
            for (int i = 0; i < inputs.Length; i++) {
                if (string.IsNullOrWhiteSpace(tokens[i])) continue;
                if (!TryEvaluateArrayValue(tokens[i], depth + 1, out FormulaArrayValue operand, preserveScalarValue: true)) return false;
                inputs[i] = operand;
                scalar &= operand.IsScalarArgument;
                rows = Math.Max(rows, operand.Rows);
                columns = Math.Max(columns, operand.Columns);
            }
            if (!TryGetFormulaRangeCellCount(1, 1, rows, columns, out int count)) return false;
            int remainingText = ArrayOperatorTextBudget;
            var values = new FormulaArgumentValue[count];
            var argumentsAtCell = new FormulaArgumentValue[tokens.Count];
            for (int row = 0; row < rows; row++) {
                for (int col = 0; col < columns; col++) {
                    if (!ReadRegexOperands(inputs, argumentsAtCell, row, col)) {
                        values[row * columns + col] = FormulaArgumentValue.Error("#N/A");
                        continue;
                    }
                    if (!TryEvaluateRegexTextElement(function, argumentsAtCell, out FormulaArgumentValue value,
                            out FormulaArgumentValue[]? expanded, expand: count == 1)) return false;
                    if (expanded != null) {
                        if (expanded.Sum(item => (long)(item.Text?.Length ?? 0)) > remainingText) return false;
                        array = new FormulaArrayValue(1, expanded.Length, expanded);
                        return true;
                    }
                    remainingText -= value.Text?.Length ?? 0;
                    if (remainingText < 0) return false;
                    values[row * columns + col] = value;
                }
            }

            array = new FormulaArrayValue(rows, columns, values, isScalarArgument: scalar);
            return true;
        }

        private static bool ReadRegexOperands(FormulaArrayValue?[] inputs, FormulaArgumentValue[] values, int row, int col) {
            for (int i = 0; i < inputs.Length; i++) {
                FormulaArrayValue? input = inputs[i];
                if (input == null) continue;
                int y = input.Rows == 1 ? 0 : row;
                int x = input.Columns == 1 ? 0 : col;
                if (y >= input.Rows || x >= input.Columns) return false;
                values[i] = input.Values[y * input.Columns + x];
            }
            return true;
        }

        private static bool TryEvaluateRegexTextElement(string function, FormulaArgumentValue[] input, out FormulaArgumentValue result,
            out FormulaArgumentValue[]? matches, bool expand) {
            result = default;
            matches = null;
            foreach (FormulaArgumentValue operand in input) {
                if (operand.IsUnresolvedFormula) return false;
                if (operand.IsError) { result = operand; return true; }
            }

            bool extract = function == "REGEXEXTRACT";
            bool replace = function == "REGEXREPLACE";
            int modeIndex = replace ? 3 : 2;
            int caseIndex = extract || replace ? modeIndex + 1 : modeIndex;
            if (!TryReadRegexOption(input, caseIndex, out int caseMode) || caseMode < 0 || caseMode > 1
                || !TryReadRegexOption(input, extract || replace ? modeIndex : -1, out int mode)
                || extract && (mode < 0 || mode > 2)) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }

            string subject = FormulaValueToText(input[0]);
            string expression = FormulaValueToText(input[1]);
            if (subject.Length > CoerceValueHelper.SharedStringCharacterLimit
                || !TryCompileFormulaRegex(expression, caseMode == 1, out FormulaRegexPattern? pattern)) return false;
            if (pattern == null) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }

            try {
                if (replace) result = ReplaceRegexText(subject, FormulaValueToText(input[2]), mode, pattern);
                else if (extract) result = ExtractRegexText(subject, mode, pattern, expand, out matches);
                else result = FormulaArgumentValue.Boolean(pattern.Regex.IsMatch(subject));
                return true;
            } catch (RegexMatchTimeoutException) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
        }

        private static bool TryReadRegexOption(FormulaArgumentValue[] input, int index, out int option) {
            option = 0;
            if (index < 0 || index >= input.Length || !input[index].HasValue) return true;
            FormulaArgumentValue value = input[index];
            double raw = value.Number.GetValueOrDefault();
            if (!value.Number.HasValue
                && !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out raw)) return false;
            raw = Math.Truncate(raw);
            if (!IsFinite(raw) || raw < int.MinValue || raw > int.MaxValue) return false;
            option = (int)raw;
            return true;
        }

        private static FormulaArgumentValue ExtractRegexText(string subject, int mode, FormulaRegexPattern pattern,
            bool expand, out FormulaArgumentValue[]? matches) {
            matches = null;
            if (mode == 2 && pattern.Groups.Length < 2) return FormulaArgumentValue.Error("#VALUE!");
            Match first = pattern.Regex.Match(subject);
            if (!first.Success) return FormulaArgumentValue.Error("#N/A");
            if (mode == 2) {
                if (expand) {
                    matches = new FormulaArgumentValue[pattern.Groups.Length - 1];
                    for (int i = 0; i < matches.Length; i++) matches[i] = ReadRegexGroup(first.Groups[pattern.Groups[i + 1]]);
                }
                return ReadRegexGroup(first.Groups[pattern.Groups[1]]);
            }

            var scalar = new FormulaArgumentValue(null, first.Value);
            if (mode == 1 && expand) {
                var values = new List<FormulaArgumentValue>();
                for (Match match = first; match.Success; match = match.NextMatch()) {
                    if (values.Count == MaxResolvedFormulaRangeCells) return FormulaArgumentValue.Error("#CALC!");
                    values.Add(new FormulaArgumentValue(null, match.Value));
                }
                matches = values.ToArray();
            }
            return scalar;
        }

        private static FormulaArgumentValue ReadRegexGroup(Group group) => group.Success
            ? new FormulaArgumentValue(null, group.Value) : FormulaArgumentValue.Error("#N/A");

        private static FormulaArgumentValue ReplaceRegexText(string subject, string replacement, int occurrence, FormulaRegexPattern pattern) {
            MatchCollection matches = pattern.Regex.Matches(subject);
            if (matches.Count == 0) return new FormulaArgumentValue(null, subject);
            int selected = occurrence <= 0 ? matches.Count + occurrence : occurrence - 1;
            if (occurrence != 0 && (selected < 0 || selected >= matches.Count)) return new FormulaArgumentValue(null, subject);
            if (!TryReadRegexReplacement(replacement, pattern, out List<(string? Literal, int Group)> pieces))
                return FormulaArgumentValue.Error("#VALUE!");

            var output = new StringBuilder(subject.Length);
            int position = 0;
            int first = occurrence == 0 ? 0 : selected;
            int end = occurrence == 0 ? matches.Count : selected + 1;
            for (int i = first; i < end; i++) {
                Match match = matches[i];
                if (!AppendRegexText(output, subject, position, match.Index - position)) return FormulaArgumentValue.Error("#VALUE!");
                foreach (var piece in pieces) {
                    if (piece.Literal is string literal) {
                        if (!AppendRegexText(output, literal, 0, literal.Length)) return FormulaArgumentValue.Error("#VALUE!");
                    } else {
                        Group group = match.Groups[piece.Group];
                        if (group.Success && !AppendRegexText(output, subject, group.Index, group.Length))
                            return FormulaArgumentValue.Error("#VALUE!");
                    }
                }
                position = match.Index + match.Length;
            }
            return AppendRegexText(output, subject, position, subject.Length - position)
                ? new FormulaArgumentValue(null, output.ToString()) : FormulaArgumentValue.Error("#VALUE!");
        }

        private static bool AppendRegexText(StringBuilder output, string text, int start, int count) {
            if (count > CoerceValueHelper.SharedStringCharacterLimit - output.Length) return false;
            output.Append(text, start, count);
            return true;
        }
    }
}
