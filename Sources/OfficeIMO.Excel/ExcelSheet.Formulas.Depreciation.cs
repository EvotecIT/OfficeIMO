namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateDepreciationValue(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            int required = function == "SLN" ? 3 : 4;
            int maximum = function == "DDB" ? 5 : required;
            if (tokens.Count < required || tokens.Count > maximum) return false;

            var values = new double[5];
            values[4] = 2;
            // An unsupported later argument keeps the formula unsupported rather than an error IFERROR could replace.
            FormulaArgumentValue? firstError = null;
            for (int i = 0; i < tokens.Count; i++) {
                if (string.IsNullOrWhiteSpace(tokens[i])) {
                    values[i] = 0;
                    continue;
                }
                if (!TryFinancialScalar(tokens[i], out values[i], out result)) return false;
                if (result.IsError) firstError ??= result;
            }
            if (firstError is { } error) {
                result = error;
                return true;
            }

            double cost = values[0], salvage = values[1], life = values[2], period = values[3];
            double depreciation;
            if (function == "SLN") {
                if (life == 0) {
                    result = FormulaArgumentValue.Error("#DIV/0!");
                    return true;
                }
                depreciation = (cost - salvage) / life;
            } else {
                if (salvage < 0 || life <= 0 || period <= 0 || period > life
                    || (function == "DDB" && (cost < 0 || values[4] <= 0))) {
                    result = FormulaArgumentValue.Error("#NUM!");
                    return true;
                }
                depreciation = function == "SYD"
                    ? (cost - salvage) * (2 * ((life - period + 1) / (life + 1)) / life)
                    : GetDecliningBalanceDepreciation(cost, salvage, life, period, values[4]);
            }

            result = IsFinite(depreciation)
                ? new FormulaArgumentValue(depreciation, null)
                : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static double GetDecliningBalanceDepreciation(double cost, double salvage, double life, double period, double factor) {
            // Before the salvage floor is reached, multiplying the remaining balance by
            // this period's rate is equivalent to applying the same rate in every prior period.
            double rate = Math.Min(1, factor / life);
            double balance = period <= 1 ? cost : cost * Math.Pow(1 - rate, period - 1);
            return Math.Min(balance * rate, Math.Max(0, balance - salvage));
        }
    }
}
