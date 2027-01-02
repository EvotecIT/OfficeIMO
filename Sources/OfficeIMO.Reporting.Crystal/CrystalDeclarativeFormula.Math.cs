using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand MathFunction(string function, Operand[] inputs) {
            if (function == "PI") {
                Signature(inputs);
                return Constant(FieldType.Number, Math.PI);
            }
            if (function is "FIX" or "ROUND" or "ROUNDUP" or "TRUNCATE") {
                Require(inputs.Length is 1 or 2 && inputs[0].Type == FieldType.Number, "Expected a number and optional precision.");
                if (inputs.Length == 1 && function is "TRUNCATE" or "FIX")
                    return NumberFunction(inputs[0], Model.ReportNumberFunction.Truncate);
                if (inputs.Length == 2) IntegerArgument(inputs[1], -15, 15);
            } else if (function is "REMAINDER" or "MROUND" or "FLOOR" or "CEILING") {
                Signature(inputs, FieldType.Number, FieldType.Number);
            } else {
                Signature(inputs, FieldType.Number);
            }

            string name = _name;
            return Call(FieldType.Number, inputs, (args, _, _) => {
                double x = (double)args[0];
                double y = args.Length == 2 ? (double)args[1] : 0;
                double result = function switch {
                    "SGN" => Math.Sign(x),
                    "INT" => Math.Floor(x),
                    "SQR" => Math.Sqrt(x),
                    "SIN" => Math.Sin(x),
                    "COS" => Math.Cos(x),
                    "TAN" => Math.Tan(x),
                    "ATN" => Math.Atan(x),
                    "EXP" => Math.Exp(x),
                    "LOG" => Math.Log(x),
                    "REMAINDER" when y != 0 => x % y,
                    "FIX" or "TRUNCATE" or "ROUND" or "ROUNDUP" =>
                        RoundPlaces(function, x, Integer(y, -15, 15, name), name),
                    "FLOOR" or "CEILING" or "MROUND" when y != 0 && (x == 0 || Math.Sign(x) == Math.Sign(y)) =>
                        RoundMultiple(function, x, y, name),
                    _ => throw OutOfRange(name)
                };
                return Finite(result, name) + 0d;
            }, integer: function is "SGN" or "INT" || inputs.Length == 1 && function is "ROUND" or "ROUNDUP");
        }

        private static double RoundPlaces(string operation, double value, int precision, string name) {
            decimal unit = 1;
            for (int i = Math.Abs(precision); i > 0; i--) unit = precision < 0 ? unit * 10 : unit / 10;
            if (TryRoundUnits(operation, value, unit, out double exact)) return exact;
            if (operation == "ROUND" && precision >= 0)
                return Math.Round(value, precision, MidpointRounding.AwayFromZero);
            double power = Math.Pow(10, Math.Abs(precision));
            double scaled = Finite(precision < 0 ? value / power : value * power, name);
            double rounded = operation switch {
                "ROUNDUP" => Math.Sign(scaled) * Math.Ceiling(Math.Abs(scaled)),
                "ROUND" => Math.Round(scaled, MidpointRounding.AwayFromZero),
                _ => Math.Truncate(scaled)
            };
            return precision < 0 ? rounded * power : rounded / power;
        }

        // Scaling a binary fraction can cross a whole number, which turned Truncate(19.99, 2) into 19.98.
        // Counting whole units in decimal keeps the number that the report shows.
        private static bool TryRoundUnits(string operation, double value, decimal unit, out double result) {
            result = 0;
            if (!TryExactDecimal(value, out decimal amount)) return false;
            try {
                decimal rest = amount % unit;
                decimal whole = amount - rest;
                bool away = rest != 0 && operation switch {
                    "ROUNDUP" or "CEILING" => true,
                    "ROUND" or "MROUND" => Math.Abs(rest) >= Math.Abs(unit) - Math.Abs(rest),
                    _ => false
                };
                if (away) whole += Math.Sign(amount) * Math.Abs(unit);
                return TryNumberFromDecimal(whole, out result);
            } catch (OverflowException) {
                return false;
            }
        }

        private static double RoundMultiple(string operation, double value, double multiple, string name) {
            if (TryExactDecimal(multiple, out decimal unit) && TryRoundUnits(operation, value, unit, out double exact)) return exact;
            double count = Finite(value / multiple, name);
            return multiple * (operation switch {
                "CEILING" => Math.Ceiling(count),
                "FLOOR" => Math.Floor(count),
                _ => Math.Round(count, MidpointRounding.AwayFromZero)
            });
        }
    }
}
