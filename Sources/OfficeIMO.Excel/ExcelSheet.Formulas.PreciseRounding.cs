namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const double MinimumNormalPreciseRoundingNumber = 2.2250738585072014e-308;

        private bool TryEvaluatePreciseRounding(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count is < 1 or > 2) return false;
            double number = 0;
            if (!string.IsNullOrWhiteSpace(tokens[0])
                && (!TryFinancialScalar(tokens[0], out number, out result) || result.IsError)) return result.IsError;
            double significance = 1;
            if (tokens.Count == 2 && !string.IsNullOrWhiteSpace(tokens[1])
                && (!TryFinancialScalar(tokens[1], out significance, out result) || result.IsError)) return result.IsError;
            double factor = Math.Abs(significance);
            if (factor < MinimumNormalPreciseRoundingNumber || Math.Abs(number) < MinimumNormalPreciseRoundingNumber) {
                result = FormulaArgumentValue.FromNumber(0);
                return true;
            }
            double value = double.IsInfinity(number / factor) ? double.NaN
                : RoundAtMultiple(number, factor, ceiling: function != "FLOOR.PRECISE");
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }
    }
}
