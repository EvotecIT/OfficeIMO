using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsNumberSystemFunction(string function) => function is "ROMAN" or "ARABIC" or "BASE" or "DECIMAL"
            or "COMBINA" or "MULTINOMIAL" or "SERIESSUM" or "PERCENTOF";

        // Roman forms 0 to 4 allow progressively wider subtractive pairs: each entry is a value and its numeral.
        private static readonly (int Value, string Numeral)[][] RomanForms = {
            new[] { (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") },
            new[] { (1000, "M"), (950, "LM"), (900, "CM"), (500, "D"), (450, "LD"), (400, "CD"), (100, "C"), (95, "VC"), (90, "XC"), (50, "L"), (45, "VL"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") },
            new[] { (1000, "M"), (990, "XM"), (950, "LM"), (900, "CM"), (500, "D"), (490, "XD"), (450, "LD"), (400, "CD"), (100, "C"), (99, "IC"), (95, "VC"), (90, "XC"), (50, "L"), (49, "IL"), (45, "VL"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") },
            new[] { (1000, "M"), (995, "VM"), (990, "XM"), (950, "LM"), (900, "CM"), (500, "D"), (495, "VD"), (490, "XD"), (450, "LD"), (400, "CD"), (100, "C"), (99, "IC"), (95, "VC"), (90, "XC"), (50, "L"), (49, "IL"), (45, "VL"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") },
            new[] { (1000, "M"), (999, "IM"), (995, "VM"), (990, "XM"), (950, "LM"), (900, "CM"), (500, "D"), (499, "ID"), (495, "VD"), (490, "XD"), (450, "LD"), (400, "CD"), (100, "C"), (99, "IC"), (95, "VC"), (90, "XC"), (50, "L"), (49, "IL"), (45, "VL"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") }
        };

        private bool TryEvaluateNumberSystem(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            switch (function) {
                case "ROMAN": return TryEvaluateRoman(tokens, out result);
                case "ARABIC": return TryEvaluateArabic(tokens, out result);
                case "DECIMAL": return TryEvaluateDecimal(tokens, out result);
                case "MULTINOMIAL": return TryEvaluateMultinomial(tokens, out result);
                case "SERIESSUM": return TryEvaluateSeriesSum(tokens, out result);
                case "PERCENTOF": return TryEvaluatePercentOf(tokens, out result);
            }
            int count = function == "BASE" ? 3 : 2;
            if (tokens.Count < 2 || tokens.Count > count) return false;
            var numbers = new double[count];
            for (int index = 0; index < tokens.Count; index++) {
                if (string.IsNullOrWhiteSpace(tokens[index])) continue;
                if (!TryFinancialScalar(tokens[index], out numbers[index], out result, allowBoolean: false)) return false;
                if (result.IsError) return true;
            }
            double first = Math.Truncate(numbers[0]), second = Math.Truncate(numbers[1]);
            if (function == "COMBINA") {
                if (first < 0 || second < 0 || first == 0 && second > 0) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
                double value = second == 0 ? 1 : CombinationCount(first + second - 1, second);
                result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            double length = Math.Truncate(numbers[2]);
            if (first < 0 || first >= 9007199254740992d || second < 2 || second > 36 || length < 0 || length > 255) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            const string digits = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            var builder = new StringBuilder();
            long remaining = (long)first, radix = (long)second;
            do {
                builder.Insert(0, digits[(int)(remaining % radix)]);
                remaining /= radix;
            } while (remaining > 0);
            if (builder.Length < length) builder.Insert(0, "0", (int)length - builder.Length);
            result = new FormulaArgumentValue(null, builder.ToString());
            return true;
        }

        private static double CombinationCount(double n, double k) {
            if (k < 0 || k > n) return 0;
            k = Math.Min(k, n - k);
            double value = 1;
            for (double index = 1; index <= k && IsFinite(value); index++) value = value * (n - k + index) / index;
            return Math.Round(value);
        }

        private bool TryEvaluateRoman(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count is < 1 or > 2) return false;
            if (!TryFinancialScalar(tokens[0], out double number, out result, allowBoolean: false)) return false;
            if (result.IsError) return true;
            int form = 0;
            if (tokens.Count == 2 && !string.IsNullOrWhiteSpace(tokens[1])) {
                if (!TryResolveFormulaArgument(tokens[1], out FormulaArgumentValue formValue) || formValue.IsUnresolvedFormula) return false;
                if (formValue.IsError) { result = formValue; return true; }
                if (formValue.IsBoolean) form = formValue.Number == 0 ? 4 : 0;
                else if (!TryFinancialScalar(tokens[1], out double formNumber, out result, allowBoolean: false)) return false;
                else if (result.IsError) return true;
                else if (formNumber < 0 || formNumber >= 5) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }
                else form = (int)formNumber;
            }
            number = Math.Truncate(number);
            if (number < 0 || number > 3999) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }
            var builder = new StringBuilder();
            int remaining = (int)number;
            foreach ((int value, string numeral) in RomanForms[form]) {
                while (remaining >= value) {
                    builder.Append(numeral);
                    remaining -= value;
                }
            }
            result = new FormulaArgumentValue(null, builder.ToString());
            return true;
        }

        private bool TryEvaluateArabic(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count != 1) return false;
            if (!TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            if (value.IsError) { result = value; return true; }
            if (value.Number.HasValue && value.SourceCellKind != ExcelCellDataKind.Text || value.Text == null && value.HasValue) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            string text = (value.Text ?? string.Empty).Trim(' ');
            bool negative = text.StartsWith("-", StringComparison.Ordinal);
            if (negative) text = text.Substring(1);
            if (text.Length > 255) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }
            double total = 0;
            for (int index = 0; index < text.Length; index++) {
                int current = RomanDigit(text[index]);
                if (current == 0) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }
                int next = index + 1 < text.Length ? RomanDigit(text[index + 1]) : 0;
                total += next > current ? -current : current;
            }
            result = FormulaArgumentValue.FromNumber(negative ? -total : total);
            return true;
        }

        private static int RomanDigit(char character) => char.ToUpperInvariant(character) switch {
            'I' => 1,
            'V' => 5,
            'X' => 10,
            'L' => 50,
            'C' => 100,
            'D' => 500,
            'M' => 1000,
            _ => 0
        };

        private bool TryEvaluateDecimal(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count != 2) return false;
            if (!TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            if (value.IsError) { result = value; return true; }
            if (!TryFinancialScalar(tokens[1], out double radixValue, out result, allowBoolean: false)) return false;
            if (result.IsError) return true;
            int radix = (int)Math.Truncate(radixValue);
            string text = FormulaValueToText(value).TrimStart(' ');
            if (radix < 2 || radix > 36 || text.Length > 255) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
            double total = 0;
            foreach (char character in text) {
                int digit = character is >= '0' and <= '9' ? character - '0'
                    : character is >= 'A' and <= 'Z' ? character - 'A' + 10
                    : character is >= 'a' and <= 'z' ? character - 'a' + 10 : 99;
                if (digit >= radix) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
                total = total * radix + digit;
            }
            result = IsFinite(total) ? FormulaArgumentValue.FromNumber(total) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryEvaluateMultinomial(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (!TryCollectSampleNumbers(tokens, false, out List<double> numbers, out result)) return false;
            if (result.IsError) return true;
            double total = 0, value = 1;
            foreach (double number in numbers) {
                double count = Math.Truncate(number);
                // The total's factorial must itself be representable; check before iterating over the count.
                if (count < 0 || total + count > 170) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
                // Multiply by C(total + count, count) one factor at a time.
                for (double index = 1; index <= count; index++) value = value * (total + index) / index;
                total += count;
            }
            if (!IsFinite(value)) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
            result = FormulaArgumentValue.FromNumber(Math.Round(value));
            return true;
        }

        private bool TryEvaluateSeriesSum(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count != 4) return false;
            var numbers = new double[3];
            for (int index = 0; index < 3; index++) {
                if (!TryFinancialScalar(tokens[index], out numbers[index], out result, allowBoolean: false)) return false;
                if (result.IsError) return true;
            }
            if (!TryEvaluateArrayValue(tokens[3], 0, out FormulaArrayValue coefficients, preserveScalarValue: true)) return false;
            double x = numbers[0], power = numbers[1], step = numbers[2], sum = 0;
            foreach (FormulaArgumentValue coefficient in coefficients.Values) {
                if (coefficient.IsUnresolvedFormula || coefficient.IsUnevaluatedFormulaCache) return false;
                if (coefficient.IsError) { result = coefficient; return true; }
                if (!coefficient.Number.HasValue || coefficient.IsBoolean || coefficient.SourceCellKind == ExcelCellDataKind.Text) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
                if (x == 0 && power <= 0) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
                // A negative base with a fractional exponent contributes nothing.
                double term = x < 0 && power != Math.Truncate(power) ? 0 : Math.Pow(x, power);
                sum += coefficient.Number.Value * term;
                power += step;
            }
            result = IsFinite(sum) ? FormulaArgumentValue.FromNumber(sum) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryEvaluatePercentOf(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count != 2) return false;
            if (!TryCollectSampleNumbers(new[] { tokens[0] }, false, out List<double> subset, out result)) return false;
            if (result.IsError) return true;
            if (!TryCollectSampleNumbers(new[] { tokens[1] }, false, out List<double> total, out result)) return false;
            if (result.IsError) return true;
            double denominator = total.Sum();
            result = denominator == 0 ? FormulaArgumentValue.Error("#DIV/0!") : FormulaArgumentValue.FromNumber(subset.Sum() / denominator);
            return true;
        }
    }
}
