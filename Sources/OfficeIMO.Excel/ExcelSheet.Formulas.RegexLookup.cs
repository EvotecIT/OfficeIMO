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
                || patterns.Length < 2) return false;

            // Every pattern searches the same values, so they are resolved once.
            int budget = MaxResolvedFormulaRangeCells;
            FormulaLookupSource? returnSource = null;
            if (!TryResolveLookupSource(tokens[1], ref budget, out FormulaLookupSource lookupSource)
                || xlookup && !TryResolveLookupSource(tokens[2], ref budget, out returnSource)) return false;
            lookupSource = lookupSource.WithPlainValues();

            // The rows after the last stored one repeat its pattern, and so its result.
            var results = new FormulaArgumentValue[patterns.StoredValues.Length];
            for (int i = 0; i < results.Length; i++) {
                FormulaArgumentValue pattern = patterns.StoredValues[i];
                if (xlookup) {
                    if (!TrySelectXLookupSource(tokens, out FormulaLookupSource selected, pattern, lookupSource, returnSource) || selected.Count != 1) return false;
                    FormulaArgumentValue match = selected[0];
                    if (match.IsUnresolvedFormula) return false;
                    results[i] = match;
                } else if (!TryEvaluateMatchValue(function, arguments, out results[i], pattern, lookupSource)) {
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
                // The last stored position stands for every later one.
                int stored = values is FormulaLookupSource { Columns: 1 } vector ? vector.StoredRows : values.Count;
                int index = searchMode == -1 ? stored - 1 : 0;
                int end = searchMode == -1 ? -1 : stored;
                int step = searchMode == -1 ? -1 : 1;
                for (; index != end; index += step) {
                    FormulaArgumentValue candidate = values[index];
                    if (candidate.IsUnresolvedFormula) { failure = candidate; return false; }
                    if (candidate.IsError || !candidate.HasValue || !pattern.Regex.IsMatch(FormulaValueToText(candidate))) continue;
                    position = searchMode == -1 && index == stored - 1 ? values.Count : index + 1;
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
