using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        // A decimal rate and exact whole periods can cancel cash flows exactly.
        // Keep fractional periods, non-representable operands and powers outside
        // decimal range on the general discount path.
        private static double? WholePeriodValue(double rate, double[] amounts, double[] periods, ReportScope scope, CancellationToken token) {
            try {
                if (!TryExactDecimal(rate, out decimal decimalRate)) return null;
                decimal basis = 1m + decimalRate;
                if (basis <= 0 || basis - 1m != decimalRate) return null;
                decimal result = 0;
                for (int i = 0; i < amounts.Length; ++i) {
                    token.ThrowIfCancellationRequested();
                    if (periods[i] != Math.Truncate(periods[i])) return null;
                    if (!TryExactDecimal(amounts[i], out decimal amount)) return null;
                    decimal factor = 1m, power = basis;
                    int exponent = (int)periods[i];
                    while (exponent > 0) {
                        scope.SpendWork(1);
                        if ((exponent & 1) != 0) factor *= power;
                        exponent >>= 1;
                        if (exponent > 0) power *= power;
                    }
                    if (factor == 0) return null;
                    decimal discounted = amount / factor;
                    // A smaller quotient keeps too few of the digits that a Number holds.
                    if (amount != 0 && Math.Abs(discounted) < 1E-12m) return null;
                    result += discounted;
                }
                return TryNumberFromDecimal(result, out double number) ? number : null;
            } catch (OverflowException) {
                return null;
            }
        }

        private Operand ReadCashFlows(string function, int depth) {
            var args = new List<Operand>();
            bool dated = function is "XNPV" or "XIRR";
            bool rateFirst = function is "NPV" or "XNPV" or "FVSCHEDULE";
            if (rateFirst) {
                args.Add(FinancialNumber(ReadValue(depth + 1)));
                Expect(TokenKind.Symbol, ",");
            }
            var flows = ReadArray(depth + 1);
            Require(flows.Element is FieldType.Number or FieldType.Currency, "The calculation requires a numeric array.");
            args.Add(flows.Expression);
            if (dated) {
                Expect(TokenKind.Symbol, ",");
                var dates = ReadArray(depth + 1);
                Require(dates.Element == FieldType.Date, "The payment dates must be an array of calendar dates.");
                args.Add(dates.Expression);
            }
            if (function == "MIRR") {
                Expect(TokenKind.Symbol, ",");
                args.Add(FinancialNumber(ReadValue(depth + 1)));
                Expect(TokenKind.Symbol, ",");
                args.Add(FinancialNumber(ReadValue(depth + 1)));
            } else if (!rateFirst && Take(TokenKind.Symbol, ",")) {
                args.Add(FinancialNumber(ReadValue(depth + 1)));
            }

            string name = _name;
            return Call(FieldType.Number, args.ToArray(), (values, scope, token) => {
                var payments = (object[])values[rateFirst ? 1 : 0];
                var dates = dated ? (object[])values[rateFirst ? 2 : 1] : null;
                if (payments.Length == 0 || dates is not null && dates.Length != payments.Length) throw OutOfRange(name);
                scope.SpendWork(payments.Length);
                var amounts = new double[payments.Length];
                var periods = new double[payments.Length];
                bool positive = false, negative = false;
                for (int i = 0; i < payments.Length; i++) {
                    token.ThrowIfCancellationRequested();
                    if (payments[i] is double number) amounts[i] = number;
                    else {
                        decimal money = RequireCurrency(payments[i], name);
                        if (!TryNumberFromDecimal(money, out amounts[i])) throw OutOfRange(name);
                        if (!TryExactDecimal(amounts[i], out var roundTrip) || roundTrip != money) throw OutOfRange(name);
                    }
                    positive |= amounts[i] > 0;
                    negative |= amounts[i] < 0;
                    periods[i] = dates is null ? function == "NPV" ? i + 1 : i
                        : ((DateTime)dates[i] - (DateTime)dates[0]).Days / 365d;
                    if (periods[i] < 0) throw OutOfRange(name);
                }
                if (function == "FVSCHEDULE") {
                    double total = (double)values[0];
                    foreach (double rate in amounts) {
                        token.ThrowIfCancellationRequested();
                        total = Finite(total * (1 + rate), name);
                    }
                    return total;
                }
                if (function != "NPV" && !(positive && negative)) throw OutOfRange(name);
                if (function == "MIRR") {
                    double finance = (double)values[1], reinvest = (double)values[2];
                    if (finance <= -1 || reinvest <= -1) throw OutOfRange(name);
                    double paid = 0, received = 0;
                    for (int i = 0; i < amounts.Length; ++i) {
                        token.ThrowIfCancellationRequested();
                        if (amounts[i] < 0) paid -= amounts[i] / Math.Pow(1 + finance, i);
                        else received += amounts[i] * Math.Pow(1 + reinvest, amounts.Length - 1 - i);
                    }
                    return Math.Pow(Finite(received, name) / Finite(paid, name), 1d / (amounts.Length - 1)) - 1;
                }
                if (rateFirst) {
                    double rate = (double)values[0];
                    if (rate <= -1) throw OutOfRange(name);
                    return WholePeriodValue(rate, amounts, periods, scope, token) ?? Discount(rate).Value;
                }
                int guessAt = dated ? 2 : 1;
                double guess = values.Length > guessAt ? (double)values[guessAt] : 0.1;
                return SolveRate(guess, Discount, token, name);

                (double Value, double Slope, double Scale) Discount(double rate) {
                    if (rate <= -1) throw OutOfRange(name);
                    scope.SpendWork(amounts.Length);
                    double value = 0, slope = 0, scale = 0;
                    for (int i = 0; i < amounts.Length; i++) {
                        token.ThrowIfCancellationRequested();
                        double discounted = amounts[i] / Finite(Math.Pow(1 + rate, periods[i]), name);
                        value += discounted;
                        scale += Math.Abs(discounted);
                        slope -= periods[i] * discounted / (1 + rate);
                    }
                    return (value, slope, scale);
                }
            });
        }
    }
}
