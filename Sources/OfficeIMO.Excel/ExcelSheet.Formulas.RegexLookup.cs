using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateRegexLookupArray(string function, string arguments, IReadOnlyList<string> tokens, int depth,
            out FormulaArrayValue array) {
            array = null!;
            bool xlookup = function == "XLOOKUP";
            int modeIndex = xlookup ? 4 : 2;
            if (tokens.Count <= modeIndex || !TryGetModernLookupMode(tokens[modeIndex], search: false, out int mode, out _)
                || mode != 3 || !TryEvaluateArrayValue(tokens[0], depth + 1, out FormulaArrayValue patterns)
                || patterns.Values.Length < 2) return false;

            var results = new FormulaArgumentValue[patterns.Values.Length];
            for (int i = 0; i < results.Length; i++) {
                FormulaArgumentValue pattern = patterns.Values[i];
                if (xlookup) {
                    if (!TrySelectXLookupSource(tokens, out FormulaLookupSource selected, pattern) || selected.Count != 1) return false;
                    FormulaArgumentValue match = selected[0];
                    if (match.IsUnresolvedFormula) return false;
                    results[i] = match;
                } else if (!TryEvaluateMatchValue(function, arguments, out results[i], pattern)) {
                    return false;
                }
            }

            array = new FormulaArrayValue(patterns.Rows, patterns.Columns, results);
            return true;
        }

        private static bool TryFindRegexLookupPosition(FormulaArgumentValue lookupValue,
            IReadOnlyList<FormulaArgumentValue> values, int searchMode, out int position, out FormulaArgumentValue failure) {
            position = 0;
            failure = default;
            if (Math.Abs(searchMode) == 2) {
                failure = FormulaArgumentValue.Error("#VALUE!");
                return false;
            }
            if (!TryCompileFormulaRegex(FormulaValueToText(lookupValue), ignoreCase: false, out FormulaRegexPattern? pattern)) {
                failure = FormulaArgumentValue.UnresolvedFormula();
                return false;
            }
            if (pattern == null) {
                failure = FormulaArgumentValue.Error("#VALUE!");
                return false;
            }

            try {
                int index = searchMode == -1 ? values.Count - 1 : 0;
                int end = searchMode == -1 ? -1 : values.Count;
                int step = searchMode == -1 ? -1 : 1;
                for (; index != end; index += step) {
                    FormulaArgumentValue candidate = values[index];
                    if (candidate.IsUnresolvedFormula) { failure = candidate; return false; }
                    if (candidate.IsError || !candidate.HasValue || !pattern.Regex.IsMatch(FormulaValueToText(candidate))) continue;
                    position = index + 1;
                    return true;
                }
                return false;
            } catch (RegexMatchTimeoutException) {
                failure = FormulaArgumentValue.Error("#VALUE!");
                return false;
            }
        }
    }
}
