namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateSecurityMaturity(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 5 || tokens.Count > 6) return false;
            for (int i = 0; i < 5; i++) {
                if (string.IsNullOrWhiteSpace(tokens[i])) {
                    result = FormulaArgumentValue.Error("#N/A");
                    return true;
                }
            }
            if (!TryReadSecurityBasis(tokens, 5, out double rawBasis, out result) || result.IsError) return result.IsError;
            if (!TryReadSecurityDate(tokens[0], out int settlement, out result) || result.IsError) return result.IsError;
            if (!TryReadSecurityDate(tokens[1], out int maturity, out result) || result.IsError) return result.IsError;
            if (!TryReadSecurityDate(tokens[2], out int issue, out result) || result.IsError) return result.IsError;
            if (!TryFinancialScalar(tokens[3], out double rate, out result, allowBoolean: false) || result.IsError) return result.IsError;
            if (!TryFinancialScalar(tokens[4], out double quote, out result, allowBoolean: false) || result.IsError) return result.IsError;
            bool price = function == "PRICEMAT";
            int basis = (int)rawBasis;
            if (issue >= settlement || settlement >= maturity || rate < 0 || quote < 0 || (!price && quote == 0)
                || rawBasis < 0 || rawBasis >= 5
                || !TryGetSecurityDayCount(issue, settlement, basis, out int accruedDays, out double yearLength)
                || !TryGetSecurityDayCount(issue, maturity, basis, out int issuedDays, out _)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }

            // Excel measures both intervals from issue. Their difference can differ from a direct 30/360 count.
            int remainingDays = issuedDays - accruedDays;
            if (!price && remainingDays == 0) {
                result = FormulaArgumentValue.FromNumber(0);
                return true;
            }
            double accruedInterest = accruedDays / yearLength * rate * 100;
            double maturityPayment = 100 + issuedDays / yearLength * rate * 100;
            double fractionToMaturity = remainingDays / yearLength;
            double value = price ? maturityPayment / (1 + fractionToMaturity * quote) - accruedInterest
                : (maturityPayment / (quote + accruedInterest) - 1) / fractionToMaturity;
            if (!IsFinite(value) && rate > 0) {
                // Evaluate the payment and accrued amounts per unit of rate if intermediate amounts overflow.
                double accruedPerRate = accruedDays / yearLength * 100;
                double maturityPerRate = issuedDays / yearLength * 100;
                if (price) {
                    double factor = 1 + fractionToMaturity * quote;
                    value = 100 / factor + rate * (maturityPerRate / factor - accruedPerRate);
                } else {
                    value = ((100 / rate + maturityPerRate) / (quote / rate + accruedPerRate) - 1) / fractionToMaturity;
                }
            }
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

    }
}
