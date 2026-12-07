namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateExclusiveOr(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count == 0 || tokens.Count > 254 || tokens.Count == 1 && string.IsNullOrWhiteSpace(tokens[0])) return false;

            int budget = MaxResolvedFormulaRangeCells;
            bool hasLogical = false, odd = false;
            FormulaArgumentValue firstError = default;
            foreach (string token in tokens) {
                if (string.IsNullOrWhiteSpace(token)) {
                    hasLogical = true;
                    continue;
                }

                if (!TryReadExclusiveOrValues(token, ref budget, out var values, out bool isReference)) return false;
                foreach (FormulaArgumentValue value in values) {
                    if (value.IsUnresolvedFormula) return false;
                    if (value.IsError) {
                        if (!firstError.IsError) firstError = value;
                    } else if (value.Number is double number && (value.IsBoolean || value.IsNumericAggregateValue)) {
                        hasLogical = true;
                        odd ^= number != 0;
                    } else if (!isReference && bool.TryParse(value.Text, out bool logical)) {
                        hasLogical = true;
                        odd ^= logical;
                    }
                }
            }

            result = firstError.IsError ? firstError
                : hasLogical ? FormulaArgumentValue.Boolean(odd) : FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        private bool TryReadExclusiveOrValues(string token, ref int budget,
            out IReadOnlyList<FormulaArgumentValue> values, out bool isReference) {
            FormulaArgumentValue priorError = _formulaReferenceError;
            _formulaReferenceError = default;
            try {
                if (TryResolveFormulaRange(token, out values, ref budget, out isReference)) {
                    if (_formulaReferenceError.IsError) values = new[] { _formulaReferenceError };
                    return true;
                }
                if (isReference || budget <= 0) return false;
                if (ExcelFormulaExpressionParser.TryParseComparison(token, out _)) {
                    if (!TryEvaluateArrayValue(token, 0, out FormulaArrayValue array)
                        || array.Values.Length > budget) return false;
                    budget -= array.Values.Length;
                    isReference = true;
                    values = array.Values;
                    return true;
                }
                if (!TryResolveFormulaArgument(token, out FormulaArgumentValue scalar)) return false;
                budget--;
                values = new[] { scalar };
                return true;
            } finally {
                _formulaReferenceError = priorError;
            }
        }
    }
}
