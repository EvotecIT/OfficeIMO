using System.Globalization;
using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal static decimal RequireCurrency(object value, string name) {
        if (value is not decimal money || !ReportNumericSum.IsCurrency(money))
            throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "Expected a four-place currency amount in range.");
        return decimal.Round(money, 4);
    }

    private sealed partial class Parser {
        // Keep currency in decimal throughout. RDL export must decline these expressions
        // until it can preserve the same precision and intermediate overflow behavior.
        private Operand CurrencyArithmetic(List<(Operand Value, bool Subtract)> terms, bool product) {
            string name = _name;
            return new Operand(CrystalSavedFieldType.Currency, terms.Any(t => t.Value.RequiresDetailRows), Evaluate,
                1 + terms.Max(t => t.Value.Depth), terms.Aggregate(PrintFields.None, (usage, t) => usage | t.Value.PrintUsage));

            object? Evaluate(ReportScope scope, CancellationToken token) {
                try {
                    decimal result = product ? 1m : 0m;
                    foreach (var (operand, subtract) in terms) {
                        token.ThrowIfCancellationRequested();
                        scope.SpendWork(1);
                        var value = operand.Value(scope, token);
                        if (value is null) return null;
                        decimal amount = value switch {
                            decimal money => RequireCurrency(money, name),
                            double n when product && n is >= int.MinValue and <= int.MaxValue && Math.Truncate(n) == n => (decimal)n,
                            _ => throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "Expected four-place currency or an Int32 multiplier.")
                        };
                        // Keep every intermediate within the signed 64-bit, four-place currency range.
                        // A decimal operation beyond that range can silently round before it overflows.
                        result = product ? result * amount : subtract ? result - amount : result + amount;
                        if (!ReportNumericSum.IsCurrency(result))
                            throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The result exceeds four-place currency range.");
                    }
                    return result;
                } catch (OverflowException error) {
                    throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The Currency result exceeds decimal range.", error);
                }
            }
        }

        private Operand ConvertNumberToCurrency(Operand input) {
            string name = _name;
            var converted = Call(CrystalSavedFieldType.Currency, [input], (args, _, _) =>
                TryCurrency((double)args[0], out decimal amount) ? amount : throw OutOfRange(name));
            // Keep a typed literal only when the runtime conversion is guaranteed to succeed.
            // An unchosen branch with an out-of-range amount must remain unevaluated.
            return _printProperty == CrystalPrintProperty.ObjectVisibility &&
                NumericLiteral(input.Definition) is double literal && TryCurrency(literal, out decimal amount)
                ? converted with { Definition = new ReportExpressionDefinition.CurrencyLiteral(amount) }
                : converted;
        }

        private static bool TryCurrency(double number, out decimal amount) {
            amount = 0;
            if (number < (double)long.MinValue / 10000d || number > (double)long.MaxValue / 10000d ||
                !TryDecimal(number, out decimal value)) return false;
            amount = decimal.Round(value, 4, MidpointRounding.ToEven);
            return ReportNumericSum.IsCurrency(amount);
        }

        // The native double-to-decimal cast differs between runtimes. Use the same
        // portable representation as report text and require a lossless trip back.
        private static bool TryExactDecimal(double value, out decimal amount) =>
            TryDecimal(value, out amount) && TryNumberFromDecimal(amount, out double original) && original == value;

        // Digits after the 28th decimal place are rounded off, for example in the residue of 0.1 + 0.2 - 0.3.
        private static bool TryDecimal(double value, out decimal amount) =>
            decimal.TryParse(OfficeRoundTripNumberText.Format(value, CultureInfo.InvariantCulture), NumberStyles.Float,
                CultureInfo.InvariantCulture, out amount);

        private static bool TryNumberFromDecimal(decimal value, out double result) =>
            OfficeRoundTripNumberText.TryParse(value.ToString(CultureInfo.InvariantCulture), NumberStyles.Float,
                CultureInfo.InvariantCulture, out result);

        private Operand CurrencyNumber(Operand value) {
            string name = _name;
            return new Operand(CrystalSavedFieldType.Number, value.RequiresDetailRows, Evaluate, value.Depth, value.PrintUsage);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                scope.SpendWork(1);
                var result = value.Value(scope, token);
                if (result is null) return null;
                return ExactNumber(RequireCurrency(result, name), name);
            }
        }

        private static double ExactNumber(decimal amount, string name) {
            if (!TryNumberFromDecimal(amount, out double number) || !TryExactDecimal(number, out var roundTrip) || roundTrip != amount)
                throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The Number field cannot preserve the decimal result.");
            return number;
        }

        private Operand ReadNumberArgument(int depth) {
            Expect(TokenKind.Symbol, "(");
            var input = ReadValue(depth + 1);
            Expect(TokenKind.Symbol, ")");
            Require(input.Type == CrystalSavedFieldType.Number, "This numeric function requires a Number operand.");
            return input;
        }

        private Operand NumberFunction(Operand input, ReportNumberFunction function) {
            string name = _name;
            return new Operand(CrystalSavedFieldType.Number, input.RequiresDetailRows, Evaluate, 1 + input.Depth, input.PrintUsage,
                IsInteger: function == ReportNumberFunction.Truncate || input.IsInteger,
                Definition: input.Definition is { } value ? new ReportExpressionDefinition.NumberFunction(function, value) : null);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(function == ReportNumberFunction.Negate ? 2 : 1);
                if (input.Value(scope, token) is not double value) return null;
                if (function == ReportNumberFunction.Negate) return Finite(-value, name);
                if (function == ReportNumberFunction.Absolute) return Math.Abs(value);
                // Adding positive zero makes the integer zero display the same on all targets.
                return Math.Truncate(value) + 0d;
            }
        }
    }
}
