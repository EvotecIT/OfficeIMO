using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateFinancialFunction(string function, string args, out double result) {
            result = 0;
            var tokens = SplitFormulaArguments(args);

            if (function == "NPV") {
                return TryEvaluateNpv(tokens, out result);
            }

            if (!TryResolveFormulaOrNumericArguments(tokens, out var numbers)) {
                return false;
            }

            switch (function) {
                case "PMT":
                    return TryEvaluatePmt(numbers, out result);
                case "PV":
                    return TryEvaluatePv(numbers, out result);
                case "FV":
                    return TryEvaluateFv(numbers, out result);
                case "NPER":
                    return TryEvaluateNper(numbers, out result);
                default:
                    return false;
            }
        }

        private bool TryEvaluatePmt(IReadOnlyList<double> numbers, out double result) {
            result = 0;
            if (numbers.Count < 3 || numbers.Count > 5) {
                return false;
            }

            double rate = numbers[0];
            double periods = numbers[1];
            double presentValue = numbers[2];
            double futureValue = numbers.Count >= 4 ? numbers[3] : 0d;
            if (!TryGetPaymentType(numbers, 4, out int type)) {
                return false;
            }
            if (periods == 0d) return FailFormula("#NUM!");

            if (Math.Abs(rate) < double.Epsilon) {
                result = -(presentValue + futureValue) / periods;
                return true;
            }

            if (!TryFinancialAnnuityFactors(rate, periods, out double factor, out double annuity, out _)
                || annuity == 0 || 1 + rate * type == 0) {
                return false;
            }

            result = -(futureValue + presentValue * factor) / ((1d + rate * type) * annuity);
            return IsFinite(result);
        }

        private static bool TryEvaluatePv(IReadOnlyList<double> numbers, out double result) {
            result = 0;
            if (numbers.Count < 3 || numbers.Count > 5) {
                return false;
            }

            double rate = numbers[0];
            double periods = numbers[1];
            double payment = numbers[2];
            double futureValue = numbers.Count >= 4 ? numbers[3] : 0d;
            if (!TryGetPaymentType(numbers, 4, out int type)) {
                return false;
            }

            if (Math.Abs(rate) < double.Epsilon) {
                result = -(futureValue + payment * periods);
                return true;
            }

            if (!TryFinancialAnnuityFactors(rate, periods, out double factor, out double annuity, out _) || factor == 0) {
                return false;
            }

            result = -(futureValue + payment * (1d + rate * type) * annuity) / factor;
            return IsFinite(result);
        }

        private static bool TryEvaluateFv(IReadOnlyList<double> numbers, out double result) {
            result = 0;
            if (numbers.Count < 3 || numbers.Count > 5) {
                return false;
            }

            double rate = numbers[0];
            double periods = numbers[1];
            double payment = numbers[2];
            double presentValue = numbers.Count >= 4 ? numbers[3] : 0d;
            if (!TryGetPaymentType(numbers, 4, out int type)) {
                return false;
            }

            if (Math.Abs(rate) < double.Epsilon) {
                result = -(presentValue + payment * periods);
                return true;
            }

            if (!TryFinancialAnnuityFactors(rate, periods, out double factor, out double annuity, out _)) {
                return false;
            }

            result = -(presentValue * factor + payment * (1d + rate * type) * annuity);
            return IsFinite(result);
        }

        private bool TryEvaluateNper(IReadOnlyList<double> numbers, out double result) {
            result = 0;
            if (numbers.Count < 3 || numbers.Count > 5) {
                return false;
            }

            double rate = numbers[0];
            double payment = numbers[1];
            double presentValue = numbers[2];
            double futureValue = numbers.Count >= 4 ? numbers[3] : 0d;
            if (!TryGetPaymentType(numbers, 4, out int type)) {
                return false;
            }

            if (Math.Abs(rate) < double.Epsilon) {
                if (Math.Abs(payment) < double.Epsilon) {
                    return false;
                }

                result = -(presentValue + futureValue) / payment;
                return IsFinite(result);
            }

            double adjustedPayment = payment * (1d + rate * type);
            double numerator = adjustedPayment - futureValue * rate;
            double denominator = presentValue * rate + adjustedPayment;
            if (Math.Abs(denominator) < double.Epsilon || 1d + rate <= 0d) {
                return false;
            }

            double ratio = numerator / denominator;
            // Payments that never settle the amount have no number of periods.
            if (ratio <= 0d) return FailFormula("#NUM!");

            double difference = -(futureValue + presentValue) * rate / denominator;
            result = (Math.Abs(difference) < 0.0001 ? FinancialLog1p(difference) : Math.Log(ratio)) / FinancialLog1p(rate);
            return IsFinite(result);
        }

        private bool TryEvaluateNpv(IReadOnlyList<string> tokens, out double result) {
            result = 0;
            if (tokens.Count < 2 || tokens.Contains(string.Empty)
                || !TryFinancialScalar(tokens[0], out double rate, out FormulaArgumentValue rateError, leaveNumberText: true)) {
                return false;
            }
            if (rateError.IsError) return FailFormula(rateError.ErrorCode!);

            int period = 1;
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            for (int index = 1; index < tokens.Count; index++) {
                List<double> values;
                if (TryResolveFormulaRange(tokens[index], out var cells, ref remainingCellBudget, out bool isReference)) {
                    // A reference adds only the numbers in it; empty cells, text and logical values take up no period.
                    // An array can end in equal numbers that are stored once, and each of them takes one.
                    if (ContainsUnresolvedFormula(cells)) return false;
                    values = new List<double>();
                    foreach (FormulaArgumentValue cell in GetAggregateValues(cells)) {
                        if (cell.IsError) return FailFormula(cell.ErrorCode!);
                        if (cell.IsNumericAggregateValue && !cell.IsBoolean) values.Add(cell.Number!.Value);
                    }
                } else if (isReference || !TryResolveFormulaArgumentNumbers(tokens[index], out values, ref remainingCellBudget)) {
                    return false;
                }

                // Without a discount factor there is only an error to find in the remaining values.
                if (rate == -1d) continue;
                foreach (double value in values) {
                    double divisor = Math.Pow(1d + rate, period);
                    if (!IsFinite(divisor) || Math.Abs(divisor) < double.Epsilon) {
                        return false;
                    }

                    result += value / divisor;
                    period++;
                }
            }

            return rate == -1d ? FailFormula("#DIV/0!") : IsFinite(result);
        }

        private static bool TryGetPaymentType(IReadOnlyList<double> numbers, int index, out int type) {
            type = 0;
            if (numbers.Count <= index) {
                return true;
            }

            if (!IsFinite(numbers[index])) return false;
            type = numbers[index] == 0 ? 0 : 1;
            return true;
        }

        private static bool IsFinite(double value) {
            return !double.IsNaN(value) && !double.IsInfinity(value);
        }

        /// <summary>Raises a number as Excel does: zero to the power of zero has no value, and to a negative power it divides by zero.</summary>
        private static FormulaArgumentValue RaiseFormulaNumber(double number, double power) {
            if (number == 0d && power <= 0d) return FormulaArgumentValue.Error(power == 0d ? "#NUM!" : "#DIV/0!");
            double result = Math.Pow(number, power);
            return IsFinite(result) ? FormulaArgumentValue.FromNumber(result) : FormulaArgumentValue.Error("#NUM!");
        }

        private static bool TryEvaluateMRound(double number, double multiple, out double result) {
            result = 0;
            if (!IsFinite(number) || !IsFinite(multiple)) {
                return false;
            }

            if (Math.Abs(multiple) < double.Epsilon) {
                result = 0;
                return true;
            }

            result = Math.Round(number / multiple, 0, MidpointRounding.AwayFromZero) * multiple;
            return IsFinite(result);
        }

        private static bool TryEvaluateMathRoundFunction(string function, IReadOnlyList<double> numbers, out double result) {
            result = 0;
            double number = numbers[0];
            double significance = numbers.Count >= 2 ? Math.Abs(numbers[1]) : 1d;
            double mode = numbers.Count >= 3 ? numbers[2] : 0d;
            if (!IsFinite(number) || !IsFinite(significance) || !IsFinite(mode)) {
                return false;
            }

            if (Math.Abs(significance) < double.Epsilon) {
                result = 0;
                return true;
            }

            double quotient = number / significance;
            if (number >= 0) {
                result = (function == "CEILING.MATH" ? Math.Ceiling(quotient) : Math.Floor(quotient)) * significance;
                return IsFinite(result);
            }

            bool useAwayFromZeroForNegative = function == "CEILING.MATH"
                ? Math.Abs(mode) >= double.Epsilon
                : Math.Abs(mode) < double.Epsilon;
            result = (useAwayFromZeroForNegative ? Math.Floor(quotient) : Math.Ceiling(quotient)) * significance;
            return IsFinite(result);
        }

    }
}
