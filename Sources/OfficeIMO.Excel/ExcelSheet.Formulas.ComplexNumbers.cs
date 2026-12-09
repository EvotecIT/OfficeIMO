using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // Excel rejects circular functions of an argument at or above 2^27.
        private const double ComplexCircularArgumentLimit = 134217728d;

        private readonly struct FormulaComplex {
            internal FormulaComplex(double real, double imaginary, char suffix) {
                Real = real;
                Imaginary = imaginary;
                Suffix = suffix;
            }

            internal double Real { get; }
            internal double Imaginary { get; }
            /// <summary>'i' or 'j' when the text named a suffix; '\0' for a real operand.</summary>
            internal char Suffix { get; }
        }

        private static bool IsComplexFunction(string function) => function.Length > 2 && function[0] == 'I' && function[1] == 'M'
            ? function is "IMABS" or "IMAGINARY" or "IMARGUMENT" or "IMCONJUGATE" or "IMCOS" or "IMCOSH" or "IMCOT"
                or "IMCSC" or "IMCSCH" or "IMDIV" or "IMEXP" or "IMLN" or "IMLOG10" or "IMLOG2" or "IMPOWER"
                or "IMPRODUCT" or "IMREAL" or "IMSEC" or "IMSECH" or "IMSIN" or "IMSINH" or "IMSQRT" or "IMSUB"
                or "IMSUM" or "IMTAN"
            : function == "COMPLEX";

        private bool TryEvaluateComplexFunction(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (function == "COMPLEX") return TryEvaluateComplexConstruction(tokens, out result);
            if (function is "IMSUM" or "IMPRODUCT") return TryEvaluateComplexAggregate(function == "IMSUM", tokens, out result);
            bool binary = function is "IMDIV" or "IMSUB" or "IMPOWER";
            if (tokens.Count != (binary ? 2 : 1)) return false;
            if (!TryReadComplexArgument(tokens[0], out FormulaComplex first, out result)) return false;
            if (result.IsError) return true;

            if (function == "IMPOWER") {
                if (!TryFinancialScalar(tokens[1], out double power, out result, allowBoolean: false)) return false;
                if (result.IsError) return true;
                return PublishComplex(ComplexPower(first, power), first.Suffix, out result);
            }
            if (binary) {
                if (!TryReadComplexArgument(tokens[1], out FormulaComplex second, out result)) return false;
                if (result.IsError) return true;
                if (!TryCombineComplexSuffix(first.Suffix, second.Suffix, out char suffix)) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
                if (function == "IMSUB")
                    return PublishComplex(first.Real - second.Real, first.Imaginary - second.Imaginary, suffix, out result);
                return PublishComplex(ComplexDivide(first.Real, first.Imaginary, second.Real, second.Imaginary), suffix, out result);
            }

            double x = first.Real, y = first.Imaginary;
            switch (function) {
                case "IMREAL":
                    result = FormulaArgumentValue.FromNumber(x);
                    return true;
                case "IMAGINARY":
                    result = FormulaArgumentValue.FromNumber(y);
                    return true;
                case "IMABS":
                    result = PublishComplexNumber(ComplexModulus(x, y));
                    return true;
                case "IMARGUMENT":
                    result = x == 0 && y == 0 ? FormulaArgumentValue.Error("#DIV/0!") : FormulaArgumentValue.FromNumber(Math.Atan2(y, x));
                    return true;
                case "IMCONJUGATE":
                    return PublishComplex(x, -y, first.Suffix, out result);
                case "IMSQRT":
                    return PublishComplex(ComplexPower(first, 0.5), first.Suffix, out result);
                case "IMEXP": {
                    double scale = Math.Exp(x);
                    return PublishComplex(scale * ExcelFormulaTrigonometry.Cos(y), scale * ExcelFormulaTrigonometry.Sin(y), first.Suffix, out result);
                }
                case "IMLN":
                case "IMLOG10":
                case "IMLOG2": {
                    if (x == 0 && y == 0) {
                        result = FormulaArgumentValue.Error("#NUM!");
                        return true;
                    }
                    double divisor = function == "IMLN" ? 1 : function == "IMLOG10" ? Math.Log(10) : Math.Log(2);
                    return PublishComplex(Math.Log(ComplexModulus(x, y)) / divisor, Math.Atan2(y, x) / divisor, first.Suffix, out result);
                }
            }

            // Circular functions reject large real parts; hyperbolic functions reject large imaginary parts.
            bool circular = function is "IMSIN" or "IMCOS" or "IMTAN" or "IMCOT" or "IMSEC" or "IMCSC";
            if (Math.Abs(circular ? x : y) >= ComplexCircularArgumentLimit) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            (double Real, double Imaginary) value = function switch {
                "IMSIN" => ComplexSine(x, y),
                "IMCOS" => ComplexCosine(x, y),
                "IMTAN" => ComplexDivide(ComplexSine(x, y), ComplexCosine(x, y)),
                "IMCOT" => ComplexDivide(ComplexCosine(x, y), ComplexSine(x, y)),
                "IMSEC" => ComplexDivide((1, 0), ComplexCosine(x, y)),
                "IMCSC" => ComplexDivide((1, 0), ComplexSine(x, y)),
                "IMSINH" => ComplexHyperbolicSine(x, y),
                "IMCOSH" => ComplexHyperbolicCosine(x, y),
                "IMSECH" => ComplexDivide((1, 0), ComplexHyperbolicCosine(x, y)),
                _ => ComplexDivide((1, 0), ComplexHyperbolicSine(x, y))
            };
            return PublishComplex(value, first.Suffix, out result);
        }

        private bool TryEvaluateComplexConstruction(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count is < 2 or > 3) return false;
            if (!TryFinancialScalar(tokens[0], out double real, out result, allowBoolean: false)) return false;
            if (result.IsError) return true;
            if (!TryFinancialScalar(tokens[1], out double imaginary, out result, allowBoolean: false)) return false;
            if (result.IsError) return true;
            char suffix = 'i';
            if (tokens.Count == 3 && !string.IsNullOrWhiteSpace(tokens[2])) {
                if (!TryResolveFormulaArgument(tokens[2], out FormulaArgumentValue suffixValue) || suffixValue.IsUnresolvedFormula) return false;
                if (suffixValue.IsError) { result = suffixValue; return true; }
                string text = FormulaValueToText(suffixValue);
                if (text is not ("" or "i" or "j")) {
                    result = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
                if (text == "j") suffix = 'j';
            }
            return PublishComplex(real, imaginary, suffix, out result);
        }

        private bool TryEvaluateComplexAggregate(bool sum, IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count is < 1 or > 255) return false;
            double real = sum ? 0 : 1, imaginary = 0;
            char suffix = '\0';
            int budget = MaxResolvedFormulaRangeCells;
            foreach (string token in tokens) {
                if (string.IsNullOrWhiteSpace(token)) continue;
                if (TryResolveFormulaRange(token, out IReadOnlyList<FormulaArgumentValue> values, ref budget, out bool isReference)) {
                    foreach (FormulaArgumentValue value in values) {
                        if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
                        if (!value.HasValue) continue;
                        if (!AccumulateComplex(value, sum, ref real, ref imaginary, ref suffix, out result)) return true;
                    }
                    continue;
                }
                if (isReference) return false;
                if (!TryResolveFormulaArgument(token, out FormulaArgumentValue scalar) || scalar.IsUnresolvedFormula) return false;
                if (!AccumulateComplex(scalar, sum, ref real, ref imaginary, ref suffix, out result)) return true;
            }
            return PublishComplex(real, imaginary, suffix == '\0' ? 'i' : suffix, out result);
        }

        private static bool AccumulateComplex(FormulaArgumentValue value, bool sum, ref double real, ref double imaginary,
            ref char suffix, out FormulaArgumentValue error) {
            if (!TryCoerceComplex(value, out FormulaComplex operand, out error)) return false;
            if (!TryCombineComplexSuffix(suffix, operand.Suffix, out suffix)) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return false;
            }
            if (sum) {
                real += operand.Real;
                imaginary += operand.Imaginary;
            } else {
                double product = real * operand.Real - imaginary * operand.Imaginary;
                imaginary = real * operand.Imaginary + imaginary * operand.Real;
                real = product;
            }
            return true;
        }

        private bool TryReadComplexArgument(string token, out FormulaComplex value, out FormulaArgumentValue error) {
            value = default;
            error = default;
            if (string.IsNullOrWhiteSpace(token)) {
                value = new FormulaComplex(0, 0, '\0');
                return true;
            }
            if (!TryResolveFormulaArgument(token, out FormulaArgumentValue resolved) || resolved.IsUnresolvedFormula) return false;
            TryCoerceComplex(resolved, out value, out error);
            return true;
        }

        private static bool TryCoerceComplex(FormulaArgumentValue value, out FormulaComplex complex, out FormulaArgumentValue error) {
            complex = default;
            error = default;
            if (value.IsError) { error = value; return false; }
            if (value.IsBoolean) { error = FormulaArgumentValue.Error("#VALUE!"); return false; }
            if (!value.HasValue) { complex = new FormulaComplex(0, 0, '\0'); return true; }
            if (value.Number.HasValue && value.SourceCellKind != ExcelCellDataKind.Text) {
                complex = new FormulaComplex(value.Number.Value, 0, '\0');
                return true;
            }
            if (TryParseComplexText(value.Text ?? string.Empty, out complex)) return true;
            error = FormulaArgumentValue.Error("#NUM!");
            return false;
        }

        /// <summary>Parses Excel's complex text: <c>x</c>, <c>yi</c>, <c>x+yi</c> or <c>x-yj</c>, with optional unit coefficients.</summary>
        private static bool TryParseComplexText(string text, out FormulaComplex value) {
            value = default;
            int start = 0;
            while (start < text.Length && text[start] == ' ') start++;
            int end = text.Length;
            if (start == end) return false;
            char last = text[end - 1];
            if (last is not ('i' or 'j')) {
                if (!TryParseComplexPart(text, start, end, out double real)) return false;
                value = new FormulaComplex(real, 0, '\0');
                return true;
            }

            // The imaginary part starts at the last sign that does not belong to an exponent.
            int split = -1;
            for (int index = end - 2; index > start; index--) {
                if (text[index] is '+' or '-' && text[index - 1] is not ('e' or 'E')) {
                    split = index;
                    break;
                }
            }
            double realPart = 0;
            int imaginaryStart = start;
            if (split > start) {
                // A doubled sign such as 1++2i keeps the second sign with the imaginary part.
                int realEnd = split;
                if (text[split - 1] is '+' or '-' && split - 1 > start) realEnd = split - 1;
                if (!TryParseComplexPart(text, start, realEnd, out realPart)) return false;
                imaginaryStart = realEnd;
            }
            int coefficientEnd = end - 1;
            double imaginary;
            int signs = imaginaryStart;
            double sign = 1;
            while (signs < coefficientEnd && text[signs] is '+' or '-') {
                if (text[signs] == '-') sign = -sign;
                signs++;
            }
            if (signs - imaginaryStart > (split > start && imaginaryStart < split ? 2 : 1)) return false;
            if (signs == coefficientEnd) {
                imaginary = sign;
            } else {
                if (!TryParseComplexPart(text, signs, coefficientEnd, out imaginary)) return false;
                imaginary *= sign;
            }
            value = new FormulaComplex(realPart, imaginary, last);
            return true;
        }

        private static bool TryParseComplexPart(string text, int start, int end, out double number) {
            number = 0;
            if (end <= start) return false;
            char first = text[start];
            int digits = first is '+' or '-' ? start + 1 : start;
            if (digits == end || !(char.IsDigit(text[digits]) || text[digits] == '.')) return false;
            for (int index = digits; index < end; index++) {
                char character = text[index];
                if (!(char.IsDigit(character) || character is '.' or 'e' or 'E' or '+' or '-')) return false;
            }
            return double.TryParse(text.Substring(start, end - start), NumberStyles.Float, CultureInfo.InvariantCulture, out number)
                && IsFinite(number);
        }

        private static bool TryCombineComplexSuffix(char current, char next, out char suffix) {
            suffix = current == '\0' ? next : current;
            return current == '\0' || next == '\0' || current == next;
        }

        private static double ComplexModulus(double x, double y) {
            double a = Math.Abs(x), b = Math.Abs(y);
            if (a < b) (a, b) = (b, a);
            if (a == 0) return 0;
            double ratio = b / a;
            return a * Math.Sqrt(1 + ratio * ratio);
        }

        private static (double Real, double Imaginary) ComplexPower(FormulaComplex value, double power) {
            double modulus = ComplexModulus(value.Real, value.Imaginary);
            if (modulus == 0) return power > 0 ? (0, 0) : (double.NaN, double.NaN);
            double scale = Math.Pow(modulus, power);
            double angle = Math.Atan2(value.Imaginary, value.Real) * power;
            return (scale * ExcelFormulaTrigonometry.Cos(angle), scale * ExcelFormulaTrigonometry.Sin(angle));
        }

        private static (double Real, double Imaginary) ComplexDivide(double a, double b, double c, double d) {
            if (c == 0 && d == 0) return (double.NaN, double.NaN);
            // Smith's method: divide through by the larger denominator part so the intermediate products neither
            // overflow nor underflow when the quotient itself is representable.
            if (Math.Abs(c) >= Math.Abs(d)) {
                double ratio = d / c, denominator = c + d * ratio;
                return ((a + b * ratio) / denominator, (b - a * ratio) / denominator);
            } else {
                double ratio = c / d, denominator = c * ratio + d;
                return ((a * ratio + b) / denominator, (b * ratio - a) / denominator);
            }
        }

        private static (double Real, double Imaginary) ComplexDivide((double Real, double Imaginary) left, (double Real, double Imaginary) right) =>
            ComplexDivide(left.Real, left.Imaginary, right.Real, right.Imaginary);

        private static (double Real, double Imaginary) ComplexSine(double x, double y) => (ExcelFormulaTrigonometry.Sin(x) * Math.Cosh(y), ExcelFormulaTrigonometry.Cos(x) * Math.Sinh(y));
        private static (double Real, double Imaginary) ComplexCosine(double x, double y) => (ExcelFormulaTrigonometry.Cos(x) * Math.Cosh(y), -ExcelFormulaTrigonometry.Sin(x) * Math.Sinh(y));
        private static (double Real, double Imaginary) ComplexHyperbolicSine(double x, double y) => (Math.Sinh(x) * ExcelFormulaTrigonometry.Cos(y), Math.Cosh(x) * ExcelFormulaTrigonometry.Sin(y));
        private static (double Real, double Imaginary) ComplexHyperbolicCosine(double x, double y) => (Math.Cosh(x) * ExcelFormulaTrigonometry.Cos(y), Math.Sinh(x) * ExcelFormulaTrigonometry.Sin(y));

        private static FormulaArgumentValue PublishComplexNumber(double value) =>
            IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");

        private static bool PublishComplex((double Real, double Imaginary) value, char suffix, out FormulaArgumentValue result) =>
            PublishComplex(value.Real, value.Imaginary, suffix, out result);

        private static bool PublishComplex(double real, double imaginary, char suffix, out FormulaArgumentValue result) {
            if (!IsFinite(real) || !IsFinite(imaginary)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            result = new FormulaArgumentValue(null, FormatComplex(real, imaginary, suffix == '\0' ? 'i' : suffix));
            return true;
        }

        private static string FormatComplex(double real, double imaginary, char suffix) {
            string realText = FormatComplexPart(real);
            string imaginaryText = FormatComplexPart(imaginary);
            if (imaginaryText == "0") return realText;
            string coefficient = imaginaryText switch { "1" => string.Empty, "-1" => "-", _ => imaginaryText };
            if (realText == "0") return coefficient + suffix;
            return realText + (imaginaryText[0] == '-' ? string.Empty : "+") + coefficient + suffix;
        }

        // Complex text carries 15 significant digits, like Excel's general number text.
        private static string FormatComplexPart(double value) {
            if (value == 0) return "0";
            string text = value.ToString("G15", CultureInfo.InvariantCulture);
            // Exponent notation applies only below 1E-7 and from 1E+21 in magnitude.
            double magnitude = Math.Abs(value);
            if (text.IndexOf('E') >= 0 && magnitude >= 1e-7 && magnitude < 1e21)
                text = decimal.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture);
            return text == "-0" ? "0" : text;
        }
    }
}
