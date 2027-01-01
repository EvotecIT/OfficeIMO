using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand Conversion(string function, Operand[] inputs) {
            Require(inputs.Length == 1, "The conversion requires one value.");
            var input = inputs[0];
            string name = _name;
            switch (function) {
                case "CBOOL":
                    Require(input.Type is FieldType.Number or FieldType.Currency, "CBool requires a Number or Currency value.");
                    return Call(FieldType.Boolean, inputs, (args, _, _) =>
                        args[0] is double number ? number != 0 : RequireCurrency(args[0], name) != 0);
                case "CCUR":
                    Require(input.Type is FieldType.Number or FieldType.Currency or FieldType.String, "CCur requires money, a number or text.");
                    return Call(FieldType.Currency, inputs, (args, scope, _) => {
                        if (args[0] is decimal money) return RequireCurrency(money, name);
                        if (args[0] is double numeric) {
                            if (numeric < (double)long.MinValue / 10000d || numeric > (double)long.MaxValue / 10000d)
                                throw OutOfRange(name);
                            money = (decimal)numeric;
                            if ((double)money != numeric) throw OutOfRange(name);
                        } else {
                            var text = (string)args[0];
                            scope.SpendWork(text.Length);
                            if (text.IndexOf('\0') >= 0 || !decimal.TryParse(text, NumberStyles.Currency, scope.Culture, out money))
                                throw OutOfRange(name);
                        }
                        return RequireCurrency(decimal.Round(money, 4, MidpointRounding.ToEven), name);
                    });
                case "VAL":
                    Signature(inputs, FieldType.String);
                    return Call(FieldType.Number, inputs, (values, scope, token) => {
                        var text = (string)values[0];
                        scope.SpendWork(text.Length);
                        return NumericPrefix(text, name, token);
                    });
                case "ISNUMERIC":
                case "NUMERICTEXT":
                    Signature(inputs, FieldType.String);
                    return Call(FieldType.Boolean, inputs, (values, scope, token) => TryNumber((string)values[0], scope, out _));
                default:
                    if (input.Type == FieldType.Number) return input;
                    if (input.Type == FieldType.Currency) return CurrencyNumber(input);
                    if (input.Type == FieldType.Boolean)
                        return Call(FieldType.Number, inputs, (values, _, _) => (bool)values[0] ? 1d : 0d, integer: true);
                    Signature(inputs, FieldType.String);
                    return Call(FieldType.Number, inputs, (values, scope, _) =>
                        TryNumber((string)values[0], scope, out double result) ? result : throw OutOfRange(name));
            }
        }

        // The predicate and conversion must agree, including for infinities and embedded NULs.
        private static bool TryNumber(string text, ReportScope scope, out double result) {
            scope.SpendWork(1L + text.Length);
            result = 0;
            return text.IndexOf('\0') < 0 && double.TryParse(text, NumberStyles.Float | NumberStyles.AllowThousands,
                scope.Culture, out result) && !double.IsInfinity(result) && !double.IsNaN(result);
        }

        private static double NumericPrefix(string text, string name, CancellationToken token) {
            var value = new StringBuilder();
            bool point = false, digit = false;
            foreach (char ch in text) {
                token.ThrowIfCancellationRequested();
                if (ch is ' ' or '\t' or '\r' or '\n') continue;
                if (ch is >= '0' and <= '9') digit = true;
                else if (ch == '.' && !point) point = true;
                else if (value.Length != 0 || ch is not ('+' or '-')) break;
                value.Append(ch);
            }
            if (!digit) return 0;
            return double.TryParse(value.ToString(), NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign,
                CultureInfo.InvariantCulture, out double number) ? Finite(number, name) : throw OutOfRange(name);
        }
    }
}
