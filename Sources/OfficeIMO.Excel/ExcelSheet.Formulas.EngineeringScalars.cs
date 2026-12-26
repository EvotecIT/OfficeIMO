namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsEngineeringScalar(string function) => function is "ERF" or "ERF.PRECISE" or "ERFC"
            or "ERFC.PRECISE" or "DELTA" or "GESTEP";

        private bool TryEvaluateEngineeringScalar(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            bool threshold = function is "DELTA" or "GESTEP";
            bool interval = function == "ERF" && tokens.Count == 2;
            if (tokens.Count < 1 || tokens.Count > (threshold || interval ? 2 : 1)) return false;
            if (!TryResolveEngineeringScalar(tokens[0], out double first, out FormulaArgumentValue firstError)) return false;
            if (!threshold && firstError.IsError) {
                result = firstError;
                return tokens.Count == 1 || TryResolveEngineeringScalar(tokens[1], out _, out _);
            }
            double second = 0;
            if (tokens.Count == 2) {
                if (interval && string.IsNullOrWhiteSpace(tokens[1])) {
                    result = FormulaArgumentValue.Error("#N/A");
                    return true;
                }
                if (!TryResolveEngineeringScalar(tokens[1], out second, out FormulaArgumentValue secondError)) return false;
                if (secondError.IsError) { result = secondError; return true; }
            }
            if (firstError.IsError) { result = firstError; return true; }
            double number;
            try {
                number = function switch {
                    "DELTA" => first == second ? 1 : 0,
                    "GESTEP" => first >= second ? 1 : 0,
                    "ERFC" or "ERFC.PRECISE" => ExcelFormulaDistributions.ComplementaryErrorFunction(first),
                    _ => interval ? ExcelFormulaDistributions.ErrorFunction(second) - ExcelFormulaDistributions.ErrorFunction(first)
                        : ExcelFormulaDistributions.ErrorFunction(first)
                };
            } catch (ExcelFormulaDistributions.NonConvergenceException) {
                return false;
            }
            result = FormulaArgumentValue.FromNumber(Math.Abs(number) < ExcelFormulaDistributions.MinimumNormalNumber ? 0 : number);
            return true;
        }

        private bool TryResolveEngineeringScalar(string token, out double number, out FormulaArgumentValue error) {
            number = 0;
            error = default;
            if (string.IsNullOrWhiteSpace(token)) return true;
            if (TryResolveFormulaRangeReference(token, out _, out int top, out int left, out int bottom, out int right)
                && (top != bottom || left != right)) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (!TryFinancialScalar(token, out number, out error, allowBoolean: false)) return false;
            if (Math.Abs(number) < ExcelFormulaDistributions.MinimumNormalNumber) number = 0;
            return true;
        }
    }
}
