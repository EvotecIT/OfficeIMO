namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateFractionalFinance(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            bool interest = function == "ISPMT";
            if (tokens.Count != (interest ? 4 : 2)) return false;

            Span<double> numbers = stackalloc double[4];
            for (int index = 0; index < tokens.Count; index++) {
                if (string.IsNullOrWhiteSpace(tokens[index])) {
                    if (interest) {
                        numbers[index] = 0;
                        continue;
                    }
                    result = FormulaArgumentValue.Error("#N/A");
                    return true;
                }
                if (!TryFinancialScalar(tokens[index], out numbers[index], out result,
                    allowBoolean: interest, allowPercentText: interest)) return false;
                if (result.IsError) return true;
            }

            result = interest
                ? CalculateEvenPrincipalInterest(numbers[0], numbers[1], numbers[2], numbers[3])
                : ConvertFractionalDollars(function == "DOLLARDE", numbers[0], numbers[1]);
            return true;
        }

        private static FormulaArgumentValue CalculateEvenPrincipalInterest(double rate, double period,
            double periods, double principal) {
            if (periods == 0) return FormulaArgumentValue.Error("#DIV/0!");
            // ISPMT measures the balance at a zero-based period with even principal payments.
            return FinancialNumberOrError((-rate * principal) * (1 - period / periods));
        }

        private static FormulaArgumentValue ConvertFractionalDollars(bool toDecimal, double amount, double denominator) {
            if (denominator < 0) return FormulaArgumentValue.Error("#NUM!");
            if (denominator < 1) return FormulaArgumentValue.Error("#DIV/0!");

            denominator = Math.Truncate(denominator);
            // The denominator determines how many decimal places encode the numerator.
            // At a power of ten the two representations are equal.
            double exponent = Math.Ceiling(Math.Log10(denominator));
            double scale = Math.Pow(10, Math.Min(exponent, 308));
            double factor = scale / denominator;
            if (exponent > 308) factor *= 10;
            double whole = Math.Truncate(amount);
            double digits = amount - whole;
            double fraction = toDecimal ? digits * factor : digits / factor;
            return FinancialNumberOrError(whole + fraction);
        }
    }
}
