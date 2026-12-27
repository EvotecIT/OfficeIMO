using System.Globalization;

namespace OfficeIMO.Drawing;

internal static class OfficeSvgTransformParser {
    private const int MaximumTransformOperations = 256;

    private enum Unit {
        None,
        Length,
        Angle
    }

    /// <summary>Reads a transform attribute, whose numbers have no units.</summary>
    internal static bool TryParse(string? value, out OfficeTransform transform) => TryParse(value, css: false, out transform, out _);

    /// <summary>
    /// Reads a transform attribute, or the CSS property, whose lengths and angles need a unit unless they are zero and
    /// whose arguments need commas. Browsers ignore a transform that breaks these rules.
    /// </summary>
    internal static bool TryParse(string? value, bool css, out OfficeTransform transform, out bool ignored) {
        ignored = false;
        transform = OfficeTransform.Identity;
        if (string.IsNullOrWhiteSpace(value)) return true;
        int index = 0;
        int operationCount = 0;
        SkipWhitespace(value!, ref index);
        if (index >= value!.Length || value[index] == ',') return false;
        while (index < value.Length) {
            if (++operationCount > MaximumTransformOperations) return false;
            int nameStart = index;
            while (index < value!.Length && IsAsciiLetter(value[index])) index++;
            if (index == nameStart) return false;
            string name = value.Substring(nameStart, index - nameStart);
            SkipWhitespace(value, ref index);
            if (index >= value.Length || value[index++] != '(') return false;
            int argumentsStart = index;
            int close = value.IndexOf(')', index);
            if (close < 0) return false;
            if (!TryParseNumbers(value, argumentsStart, close, 6, out IReadOnlyList<double> arguments, out IReadOnlyList<Unit> units, out bool commas)) return false;
            if (!HasValidUnits(name, arguments, units, css) || css && !commas) {
                ignored = true;
                transform = OfficeTransform.Identity;
                return false;
            }
            if (!TryCreateTransform(name, arguments, out OfficeTransform current)) return false;
            transform = current.Then(transform);
            index = close + 1;
            // Functions may follow each other directly: "translate(5 5)scale(2)".
            SkipWhitespace(value, ref index);
            if (index >= value.Length) return true;
            if (value[index] == ',') {
                index++;
                SkipWhitespace(value, ref index);
                if (index >= value.Length || value[index] == ',') return false;
            }
        }
        return true;
    }

    private static bool HasValidUnits(string name, IReadOnlyList<double> values, IReadOnlyList<Unit> units, bool css) {
        // Only the property has these names. Other unknown functions are not a matter of units.
        if (name is "translateX" or "translateY" or "scaleX" or "scaleY") {
            if (!css) return false;
        } else if (name is not ("matrix" or "translate" or "scale" or "rotate" or "skewX" or "skewY")) {
            return true;
        }
        Unit expected = !css ? Unit.None : name switch {
            "translate" or "translateX" or "translateY" => Unit.Length,
            "rotate" or "skewX" or "skewY" => Unit.Angle,
            _ => Unit.None
        };
        if (css && name == "rotate" && values.Count != 1) return false;
        for (int index = 0; index < values.Count; index++) {
            if (units[index] != expected && (units[index] != Unit.None || values[index] != 0D)) return false;
        }
        return true;
    }

    private static bool TryCreateTransform(string name, IReadOnlyList<double> values, out OfficeTransform transform) {
        transform = OfficeTransform.Identity;
        switch (name) {
            case "matrix":
                if (values.Count != 6) return false;
                transform = new OfficeTransform(values[0], values[1], values[2], values[3], values[4], values[5]);
                return true;
            case "translate":
                if (values.Count is < 1 or > 2) return false;
                transform = OfficeTransform.Translate(values[0], values.Count == 2 ? values[1] : 0D);
                return true;
            case "translateX" or "translateY":
                if (values.Count != 1) return false;
                transform = name == "translateX" ? OfficeTransform.Translate(values[0], 0D) : OfficeTransform.Translate(0D, values[0]);
                return true;
            case "scaleX" or "scaleY":
                if (values.Count != 1) return false;
                transform = name == "scaleX" ? OfficeTransform.Scale(values[0], 1D) : OfficeTransform.Scale(1D, values[0]);
                return true;
            case "scale":
                if (values.Count is < 1 or > 2) return false;
                transform = OfficeTransform.Scale(values[0], values.Count == 2 ? values[1] : values[0]);
                return true;
            case "rotate":
                if (values.Count != 1 && values.Count != 3) return false;
                transform = values.Count == 1
                    ? OfficeTransform.RotateDegrees(values[0])
                    : OfficeTransform.RotateDegrees(values[0], values[1], values[2]);
                return true;
            case "skewX":
                if (values.Count != 1) return false;
                double tangentX = Math.Tan(values[0] * Math.PI / 180D);
                if (!IsFinite(tangentX)) return false;
                transform = new OfficeTransform(1D, 0D, tangentX, 1D, 0D, 0D);
                return true;
            case "skewY":
                if (values.Count != 1) return false;
                double tangentY = Math.Tan(values[0] * Math.PI / 180D);
                if (!IsFinite(tangentY)) return false;
                transform = new OfficeTransform(1D, tangentY, 0D, 1D, 0D, 0D);
                return true;
            default:
                return false;
        }
    }

    private static bool TryParseNumbers(string value, int startIndex, int endIndex, int maximumNumbers,
        out IReadOnlyList<double> numbers, out IReadOnlyList<Unit> units, out bool commas) {
        commas = true;
        var result = new List<double>(maximumNumbers);
        numbers = result;
        var kinds = new List<Unit>(maximumNumbers);
        units = kinds;
        int index = startIndex;
        while (index < endIndex && IsSvgWhitespace(value[index])) index++;
        if (index >= endIndex || value[index] == ',') return false;
        while (index < endIndex) {
            if (result.Count >= maximumNumbers) return false;
            int start = index;
            if (value[index] is '+' or '-') index++;
            bool digits = false;
            while (index < endIndex && IsAsciiDigit(value[index])) {
                digits = true;
                index++;
            }
            if (index < endIndex && value[index] == '.') {
                index++;
                while (index < endIndex && IsAsciiDigit(value[index])) {
                    digits = true;
                    index++;
                }
            }
            if (!digits) return false;
            if (index < endIndex && (value[index] is 'e' or 'E')) {
                index++;
                if (index < endIndex && (value[index] is '+' or '-')) index++;
                int exponentDigits = index;
                while (index < endIndex && IsAsciiDigit(value[index])) index++;
                if (index == exponentDigits) return false;
            }
            int length = index - start;
            if (length > 128
                || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Substring(start, length), NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                || !IsFinite(number)) return false;
            if (!TryReadUnit(value, endIndex, ref index, out double scale, out Unit unit) || !IsFinite(number * scale)) return false;
            result.Add(number * scale);
            kinds.Add(unit);
            bool hasWhitespace = false;
            while (index < endIndex && IsSvgWhitespace(value[index])) {
                hasWhitespace = true;
                index++;
            }
            if (index >= endIndex) return true;
            if (value[index] == ',') {
                index++;
                while (index < endIndex && IsSvgWhitespace(value[index])) index++;
                if (index >= endIndex || value[index] == ',') return false;
            } else if (!hasWhitespace && value[index] is not ('-' or '+' or '.')) {
                return false;
            } else {
                commas = false;
            }
        }
        return result.Count > 0;
    }

    /// <summary>Reads the unit a transform in a style sheet carries, such as px or deg.</summary>
    private static bool TryReadUnit(string value, int endIndex, ref int index, out double scale, out Unit unit) {
        int start = index;
        while (index < endIndex && IsAsciiLetter(value[index])) index++;
        string name = value.Substring(start, index - start).ToLowerInvariant();
        unit = name switch {
            "" => Unit.None,
            "deg" or "rad" or "grad" or "turn" => Unit.Angle,
            _ => Unit.Length
        };
        scale = name switch {
            "" or "px" or "deg" => 1D,
            "pt" => 96D / 72D,
            "pc" => 16D,
            "in" => 96D,
            "cm" => 96D / 2.54D,
            "mm" => 96D / 25.4D,
            "rad" => 180D / Math.PI,
            "grad" => 0.9D,
            "turn" => 360D,
            _ => double.NaN
        };
        return !double.IsNaN(scale);
    }

    private static void SkipWhitespace(string value, ref int index) {
        while (index < value.Length && IsSvgWhitespace(value[index])) index++;
    }

    private static bool IsAsciiDigit(char value) => value is >= '0' and <= '9';

    private static bool IsAsciiLetter(char value) =>
        value is >= 'A' and <= 'Z' or >= 'a' and <= 'z';

    private static bool IsSvgWhitespace(char value) => value is ' ' or '\t' or '\r' or '\n';

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
