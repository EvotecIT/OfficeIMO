namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateCumulativeCashFlow(string function, string arguments, out FormulaArgumentValue result) =>
            function == "MIRR" ? TryEvaluateMirr(arguments, out result)
                : TryEvaluateCumulativePayment(function, arguments, out result);

        private bool TryEvaluateMirr(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 3) return false;
            if (!TryFinancialScalar(tokens[1], out double finance, out FormulaArgumentValue financeError)
                || !TryFinancialScalar(tokens[2], out double reinvest, out FormulaArgumentValue reinvestError)) return false;
            result = financeError.IsError ? financeError : reinvestError;
            if (result.IsError) return true;

            int budget = MaxResolvedFormulaRangeCells;
            if (!TryResolveFinancialSeries(tokens[0], ref budget, out var source)
                || source.Any(value => value.IsUnresolvedFormula)) return false;
            result = source.FirstOrDefault(value => value.IsError);
            if (result.IsError) return true;

            var payments = new List<double>(source.Count);
            foreach (FormulaArgumentValue value in source)
                if (!value.IsBoolean && value.IsNumericAggregateValue) payments.Add(value.Number!.Value);
            if (payments.Count < 2) {
                result = FormulaArgumentValue.Error("#DIV/0!");
                return true;
            }

            double present = 0, presentCorrection = 0, future = 0, futureCorrection = 0;
            for (int period = 0; period < payments.Count; period++) {
                double payment = payments[period];
                if (payment < 0) {
                    if (finance == -1 && period != 0) {
                        result = FormulaArgumentValue.Error("#DIV/0!");
                        return true;
                    }
                    AddFinancialTerm(ref present, ref presentCorrection, payment / Math.Pow(1 + finance, period));
                } else if (payment > 0) {
                    if (reinvest == -1) {
                        result = FormulaArgumentValue.Error("#DIV/0!");
                        return true;
                    }
                    AddFinancialTerm(ref future, ref futureCorrection,
                        payment * Math.Pow(1 + reinvest, payments.Count - 1 - period));
                }
            }
            result = present == 0 ? FormulaArgumentValue.Error("#DIV/0!")
                : FinancialNumberOrError(Math.Pow(future / -present, 1d / (payments.Count - 1)) - 1);
            return true;
        }

        private bool TryEvaluateCumulativePayment(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 6) return false;
            var numbers = new double[6];
            for (int index = 0; index < tokens.Count; index++) {
                if (!TryFinancialScalar(tokens[index], out numbers[index], out FormulaArgumentValue error, allowBoolean: false))
                    return false;
                if (!result.IsError && error.IsError) result = error;
            }
            if (result.IsError) return true;

            double rate = numbers[0], periods = numbers[1], present = numbers[2];
            double start = numbers[3], end = numbers[4], type = numbers[5];
            if (rate <= 0 || periods <= 0 || present <= 0 || start < 1 || start > end || end > periods || (type != 0 && type != 1)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            // Excel's interest result is zero when the compounded unit rounds to one.
            if (function == "CUMIPMT" && 1 + rate == 1) {
                result = FormulaArgumentValue.FromNumber(0);
                return true;
            }

            double first = Math.Ceiling(start), last = Math.Floor(end);
            if (last < first) {
                result = FormulaArgumentValue.FromNumber(0);
                return true;
            }
            if (!TryEvaluatePmt(new[] { rate, periods, present, 0d, type }, out double payment)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            double count = last - first + 1;
            bool beginsAtFirstPayment = type == 1 && first == 1;
            if (beginsAtFirstPayment) {
                // Payment one happens before any interest accrues.
                if (count == 1) {
                    result = FormulaArgumentValue.FromNumber(function == "CUMPRINC" ? payment : 0);
                    return true;
                }
                count--;
            }
            // Principal equals the payment discounted by the number of periods
            // remaining. The sum of those discounts is a geometric series.
            double logarithm = FinancialLog1p(rate);
            double distance = (periods - last + 1) * logarithm;
            double discount = Math.Exp(-distance);
            double discountSeries = count == 1 ? 1
                : FinancialExpm1(-count * logarithm) / (-rate / (1 + rate));
            double total;
            if (function == "CUMPRINC") {
                total = payment * (discount * discountSeries + (beginsAtFirstPayment ? 1 : 0));
            } else if (count * logarithm < 0.0001) {
                // Expand the small part of the geometric sum that would otherwise
                // cancel against the period count. The other part uses expm1 directly.
                double lastOffset = (count - 1) * logarithm;
                double scaledCount = count * logarithm;
                double sum1 = count * lastOffset / 2;
                double sum2 = count * lastOffset * (2 * lastOffset + logarithm) / 6;
                double sum3 = count * lastOffset * lastOffset * scaledCount / 4;
                double sum4 = count * lastOffset * (2 * lastOffset + logarithm)
                    * (3 * lastOffset * scaledCount - logarithm * logarithm) / 30;
                total = payment * (-count * FinancialExpm1(-distance)
                    + discount * (sum1 - sum2 / 2 + sum3 / 6 - sum4 / 24));
            } else {
                total = payment * (count - discount * discountSeries);
            }
            result = FinancialNumberOrError(total);
            return true;
        }
    }
}
