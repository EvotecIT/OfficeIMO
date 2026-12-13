namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsDepreciationFunction(string function) => function.Length switch {
            2 => function == "DB",
            3 => function is "SLN" or "SYD" or "DDB" or "VDB",
            _ => false
        };

        private bool TryEvaluateDepreciationFunction(string function, string arguments, out FormulaArgumentValue result) =>
            function is "DB" or "VDB" ? TryEvaluateDecliningBalanceValue(function, arguments, out result)
                : TryEvaluateDepreciationValue(function, arguments, out result);

        private bool TryEvaluateDecliningBalanceValue(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            bool fixedRate = function == "DB";
            if (fixedRate ? tokens.Count < 4 || tokens.Count > 5 : tokens.Count < 5 || tokens.Count > 7) return false;

            var numbers = new double[6];
            numbers[4] = 12;
            numbers[5] = 2;
            for (int i = 0; i < Math.Min(tokens.Count, numbers.Length); i++) {
                if (string.IsNullOrWhiteSpace(tokens[i])) {
                    numbers[i] = 0;
                    continue;
                }
                if (!TryFinancialScalar(tokens[i], out numbers[i], out result)) return false;
                if (result.IsError) return true;
            }

            double cost = numbers[0], salvage = numbers[1], life = numbers[2];
            double start = numbers[3], end = numbers[4], factor = numbers[5];
            bool decliningOnly = false;
            if (tokens.Count == 7 && !string.IsNullOrWhiteSpace(tokens[6])) {
                if (!TryResolveFormulaArgument(tokens[6], out var flag) || flag.IsUnresolvedFormula) return false;
                if (flag.IsError) { result = flag; return true; }
                if (flag.Number.HasValue) decliningOnly = flag.Number.Value != 0;
                else if (flag.HasValue && !bool.TryParse(flag.Text, out decliningOnly)) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
            }

            if (cost < 0 || salvage < 0 || life < 0) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }

            double depreciation;
            if (fixedRate) {
                double month = Math.Truncate(end);
                double period = Math.Truncate(start);
                double lastFullPeriod = Math.Truncate(life);
                bool hasPartialLastPeriod = month < 12;
                if (life == 0 || start <= 0 || month < 1 || month > 12
                    || period > lastFullPeriod + (hasPartialLastPeriod ? 1 : 0)) {
                    result = FormulaArgumentValue.Error("#NUM!");
                    return true;
                }
                if (period > MaxResolvedFormulaRangeCells) return false;
                depreciation = GetFixedDecliningBalance(cost, salvage, life, period, month, lastFullPeriod);
            } else {
                if (start < 0 || end < start || end > life || factor < 0) {
                    result = FormulaArgumentValue.Error("#NUM!");
                    return true;
                }
                if (life == 0) {
                    result = FormulaArgumentValue.Error("#DIV/0!");
                    return true;
                }
                if (end > MaxResolvedFormulaRangeCells) return false;
                double rate = Math.Min(1, factor / life);
                depreciation = start == end ? 0 : GetVariableDecliningBalance(cost, salvage, life, start, end, rate, decliningOnly);
            }

            result = IsFinite(depreciation) ? FormulaArgumentValue.FromNumber(depreciation) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static double GetFixedDecliningBalance(double cost, double salvage, double life, double period,
            double month, double lastFullPeriod) {
            if (cost == 0) return 0;
            double rate = OfficeRounding.Round(1 - Math.Pow(salvage / cost, 1 / life), 3, MidpointRounding.AwayFromZero);
            double firstPeriod = cost * rate * (month / 12);
            if (period == 0 || period == 1 && lastFullPeriod > 0) return firstPeriod;
            double remaining = cost - firstPeriod;
            for (int year = 2; year < period; year++) remaining -= remaining * rate;
            double periodFraction = period > lastFullPeriod ? (12 - month) / 12 : 1;
            return remaining * rate * periodFraction;
        }

        private static double GetVariableDecliningBalance(double cost, double salvage, double life,
            double start, double end, double rate, bool decliningOnly) {
            if (decliningOnly || start == Math.Truncate(start)) {
                return SumVariableDecliningBalance(cost, salvage, life, start, end, rate, decliningOnly);
            }
            if (cost < salvage && start >= 1) return 0;

            // Excel establishes the balance with declining depreciation alone before
            // starting a new schedule at a fractional lower bound.
            double alreadyDepreciated = SumVariableDecliningBalance(cost, salvage, life, 0, start, rate, decliningOnly: true);
            return SumVariableDecliningBalance(cost - alreadyDepreciated, salvage, life - start, 0, end - start, rate, decliningOnly: false);
        }

        private static double SumVariableDecliningBalance(double balance, double salvage, double life,
            double start, double end, double rate, bool decliningOnly) {
            if (decliningOnly && balance < salvage) return 0;
            double total = 0;
            double? straightLine = null;
            for (int period = 0; period < end && balance != salvage; period++) {
                double remaining = balance - salvage;
                double declining = Math.Min(balance * rate, remaining);
                if (!decliningOnly && !straightLine.HasValue && remaining > 0 && declining < remaining / (life - period)) {
                    straightLine = remaining / (life - period);
                }
                double depreciation = straightLine ?? declining;
                double overlap = Math.Max(0, Math.Min(end, period + 1) - Math.Max(start, period));
                total += depreciation * overlap;
                balance -= depreciation;
            }
            return total;
        }
    }
}
