namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const double MinimumNormalScalarMathNumber = 2.2250738585072014e-308;

        private bool TryEvaluateExtraScalarMath(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            bool quotient = function == "QUOTIENT";
            if (tokens.Count != (quotient ? 2 : 1)) return false;
            if (quotient && (string.IsNullOrWhiteSpace(tokens[0]) || string.IsNullOrWhiteSpace(tokens[1]))) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }
            double first = 0;
            // These came from an add-in, which takes no range. An argument that cannot be calculated still leaves the call alone.
            bool IsSeveralCells(string token) => MayBeRange(token)
                && TryResolveFormulaRangeReferenceWithError(token, out _, out int top, out int left, out int bottom, out int right, out _)
                && (top != bottom || left != right);
            if (tokens.Any(IsSeveralCells)) {
                if (tokens.Any(token => !IsSeveralCells(token) && !TryFinancialScalar(token, out _, out _, allowBoolean: false))) return false;
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (!string.IsNullOrWhiteSpace(tokens[0])
                && (!TryFinancialScalar(tokens[0], out first, out result, allowBoolean: false) || result.IsError)) return result.IsError;
            if (Math.Abs(first) < MinimumNormalScalarMathNumber) first = 0;
            double value;
            if (quotient) {
                if (!TryFinancialScalar(tokens[1], out double divisor, out result, allowBoolean: false) || result.IsError)
                    return result.IsError;
                if (Math.Abs(divisor) < MinimumNormalScalarMathNumber) {
                    result = FormulaArgumentValue.Error("#DIV/0!");
                    return true;
                }
                value = Math.Truncate(first / divisor);
            } else if (function == "SQRTPI") {
                value = Math.Sqrt(first * Math.PI);
            } else {
                // 300 double factorial is finite, while 301 double factorial overflows binary64.
                if (first <= -2 || first >= 301) {
                    result = FormulaArgumentValue.Error("#NUM!");
                    return true;
                }
                int limit = (int)first;
                value = 1;
                for (int factor = (limit & 1) == 0 ? 2 : 3; factor <= limit; factor += 2) value *= factor;
            }
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }
    }
}
