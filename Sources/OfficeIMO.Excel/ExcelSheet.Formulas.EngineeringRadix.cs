using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsIntegerRadixFunction(string function) => function is
            "BIN2DEC" or "BIN2HEX" or "BIN2OCT" or "DEC2BIN" or "DEC2HEX" or "DEC2OCT"
            or "HEX2BIN" or "HEX2DEC" or "HEX2OCT" or "OCT2BIN" or "OCT2DEC" or "OCT2HEX";

        private bool TryEvaluateIntegerRadixFunction(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            var (inputRadix, inputWidth) = EngineeringRadix(function[0]);
            var (outputRadix, outputWidth) = EngineeringRadix(function[4]);
            if (tokens.Count == 0 || tokens.Count > (outputRadix == 10 ? 1 : 2)) return false;

            // Excel coerces Places before the source value, even for negative results that do not use padding.
            bool hasPlaces = tokens.Count == 2 && !string.IsNullOrWhiteSpace(tokens[1]);
            double rawPlaces = 0;
            if (hasPlaces && (!TryFinancialScalar(tokens[1], out rawPlaces, out result, allowBoolean: false) || result.IsError)) {
                return result.IsError;
            }

            long signed;
            long signBit = outputRadix == 10 ? 0 : 1L << (outputWidth - 1);
            if (inputRadix == 10) {
                if (!TryFinancialScalar(tokens[0], out double decimalInput, out result, allowBoolean: false) || result.IsError)
                    return result.IsError;
                double integer = Math.Truncate(decimalInput);
                if (integer < -signBit || integer >= signBit) {
                    result = FormulaArgumentValue.Error("#NUM!");
                    return true;
                }
                signed = (long)integer;
            } else {
                if (!TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue input) || input.IsUnresolvedFormula) return false;
                if (input.IsError || input.IsBoolean) {
                    result = input.IsError ? input : FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
                if (!TryParseEngineeringInteger(input, inputRadix, inputWidth, out signed)) {
                    result = FormulaArgumentValue.Error("#NUM!");
                    return true;
                }
            }
            if (outputRadix == 10) {
                result = FormulaArgumentValue.FromNumber(signed);
                return true;
            }

            if (signed < -signBit || signed >= signBit) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            double width = Math.Truncate(rawPlaces);
            if (hasPlaces && (width < 1 || width > 10)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            int places = (int)width;
            if (signed < 0) {
                signed += 1L << outputWidth;
                places = 10;
            }
            string formatted = Convert.ToString(signed, outputRadix).ToUpperInvariant();
            if (places > 0 && formatted.Length > places) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            result = new FormulaArgumentValue(null, formatted.PadLeft(places, '0'));
            return true;
        }

        private static (int Radix, int Width) EngineeringRadix(char type) => type switch {
            'B' => (2, 10),
            'O' => (8, 30),
            'H' => (16, 40),
            _ => (10, 0)
        };

        private static bool TryParseEngineeringInteger(FormulaArgumentValue input, int radix, int width, out long value) {
            value = 0;
            if (!input.HasValue) return true;
            string text = input.Number.HasValue && input.Number.Value == Math.Truncate(input.Number.Value)
                ? input.Number.Value.ToString("0", CultureInfo.InvariantCulture) : FormulaValueToText(input);
            if (text.Length > 10) return false;
            foreach (char character in text) {
                int digit = character switch {
                    >= '0' and <= '9' => character - '0',
                    >= 'A' and <= 'F' => character - 'A' + 10,
                    >= 'a' and <= 'f' => character - 'a' + 10,
                    _ => radix
                };
                if (digit >= radix) return false;
                value = value * radix + digit;
            }
            long signBit = 1L << (width - 1);
            if (text.Length == 10 && value >= signBit) value -= 1L << width;
            return true;
        }
    }
}
