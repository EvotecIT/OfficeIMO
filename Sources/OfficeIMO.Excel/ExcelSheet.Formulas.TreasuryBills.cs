namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateTreasuryBill(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 3) return false;
            if (tokens.Any(string.IsNullOrWhiteSpace)) { result = FormulaArgumentValue.Error("#N/A"); return true; }
            if (!TryReadFormulaDateArgument(tokens[0], out int settlement, out FormulaArgumentValue settlementError)
                || !TryReadFormulaDateArgument(tokens[1], out int maturity, out FormulaArgumentValue maturityError)
                || !TryFinancialScalar(tokens[2], out double quote, out FormulaArgumentValue quoteError, allowBoolean: false)) return false;
            result = settlementError.IsError ? settlementError : maturityError.IsError ? maturityError : quoteError;
            if (result.IsError) return true;
            if (quote <= 0 || !TryGetTreasuryMaturity(settlement, maturity, out int days)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }

            double value;
            if (function == "TBILLYIELD") {
                value = (100 - quote) / quote * (360d / days);
            } else {
                double discount = quote * days;
                if (function == "TBILLPRICE") {
                    // The Windows Excel cache uses par when this intermediate overflows.
                    value = IsFinite(discount) ? 100 * (1 - discount / 360) : 100;
                    if (value < 0) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
                } else {
                    if (discount >= 360) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
                    value = days <= 182 ? 365 * quote / (360 - discount) : CalculateTreasuryLongEquivalent(quote, days);
                }
            }

            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryGetTreasuryMaturity(int settlement, int maturity, out int days) {
            days = maturity - settlement;
            if (days <= 0 || days > 366 || !TryGetDateFromSerial(settlement, out DateTime date) || date.Year == 9999) return false;
            // Advancing the calendar year retains the day as an offset into its month.
            // A leap-day settlement therefore reaches March 1 in the next year.
            double anniversary = ToExcelDateSerial(new DateTime(date.Year + 1, date.Month, 1))
                + GetFormulaCalendarDay(settlement, date) - 1;
            return maturity <= anniversary;
        }

        private static double CalculateTreasuryLongEquivalent(double discount, int days) {
            double yearFraction = days / (days == 366 ? 366d : 365d);
            double price = 100 - 100 * discount * days / 360;
            double remaining = 2 * yearFraction - 1;
            return 2 * (Math.Sqrt(yearFraction * yearFraction - remaining * (1 - 100 / price)) - yearFraction) / remaining;
        }
    }
}
