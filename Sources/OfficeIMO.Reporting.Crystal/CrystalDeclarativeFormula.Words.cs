using System.Globalization;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadAmountInWords(Operand[] arguments) {
            Require(arguments.Length is >= 1 and <= 3 && arguments[0].Type is FieldType.Number or FieldType.Currency,
                "ToWords needs a Number or Currency value and optional precision and form.");
            if (arguments.Length > 1) IntegerArgument(arguments[1], 0, 9);
            if (arguments.Length > 2) IntegerArgument(arguments[2], 0, 2);
            string name = _name;
            return Call(FieldType.String, arguments, (values, scope, _) => {
                if (scope.Culture.Name.Length != 0 && scope.Culture.TwoLetterISOLanguageName != "en")
                    throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", name, "ToWords requires an English report culture.");
                int places = values.Length > 1 ? Integer(values[1], 0, 9, name) : 2;
                if (values.Length > 2) Integer(values[2], 0, 2, name);
                decimal amount;
                if (values[0] is decimal currency) amount = RequireCurrency(currency, name);
                else if (!TryExactDecimal((double)values[0], out amount)) throw OutOfRange(name);
                if (amount <= -1_000_000_000_000_000m || amount >= 1_000_000_000_000_000m) throw OutOfRange(name);
                decimal rounded = decimal.Round(amount, places, MidpointRounding.AwayFromZero);
                decimal magnitude = Math.Abs(rounded);
                if (magnitude >= 1_000_000_000_000_000m) throw OutOfRange(name);
                long whole = (long)magnitude;
                string result = (rounded < 0 ? "negative " : "") + SpellWhole(whole);
                if (places == 0) return result;
                int denominator = 1;
                for (int i = 0; i < places; ++i) denominator *= 10;
                int numerator = (int)((magnitude - whole) * denominator);
                string digits = numerator == 0 ? new string('x', places)
                    : numerator.ToString(CultureInfo.InvariantCulture).PadLeft(places, '0');
                return result + " and " + digits + "/" + denominator.ToString(CultureInfo.InvariantCulture);
            });
        }

        private static readonly string[] SmallNumbers = [
            "zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten",
            "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"
        ];
        private static readonly string[] Tens = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"];
        private static readonly string[] Magnitudes = ["", " thousand", " million", " billion", " trillion"];

        private static string SpellWhole(long value) {
            if (value == 0) return SmallNumbers[0];
            var parts = new List<string>(Magnitudes.Length);
            for (int i = 0; value > 0; i++, value /= 1000) {
                int block = (int)(value % 1000);
                if (block == 0) continue;
                string words = block >= 100 ? SmallNumbers[block / 100] + " hundred" : "";
                int rest = block % 100;
                if (rest > 0) {
                    if (words.Length > 0) words += " ";
                    words += rest < 20 ? SmallNumbers[rest] : Tens[rest / 10];
                    if (rest >= 20 && rest % 10 != 0) words += "-" + SmallNumbers[rest % 10];
                }
                parts.Add(words + Magnitudes[i]);
            }
            parts.Reverse();
            return string.Join(" ", parts);
        }
    }
}
