using System.Numerics;
using OfficeIMO.Json;

namespace OfficeIMO.Yaml;

internal static partial class YamlSchemaResolver {
    /// <summary>Reads the exact decimal value of a valid finite YAML scalar without a binary floating-point conversion.</summary>
    internal static bool TryParseExactNumber(YamlScalar scalar, out JsonExactNumber value) =>
        TryParseExactNumber(scalar.ValueSpan, scalar.NumericSchema, scalar.Kind, out value);

    internal static bool TryParseExactNumber(ReadOnlySpan<char> text, YamlSchema schema, YamlScalarKind kind, out JsonExactNumber value) {
        value = default;
        switch (kind) {
            case YamlScalarKind.Integer when TryParseInt64(text, schema, out long small):
                value = JsonExactNumber.FromInt64(small);
                return true;
            case YamlScalarKind.Integer when IsInteger(text, schema) && IsPlainDecimal(text, schema):
                // The text is the number already; a BigInteger would take time in proportion to the square of its length.
                return JsonExactNumber.TryParse(text.ToString(), out value);
            case YamlScalarKind.Integer when TryParseBigInteger(text, schema, out BigInteger big):
                return JsonExactNumber.TryParse(big.ToString(CultureInfo.InvariantCulture), out value);
            case YamlScalarKind.Float when GetFloatNumberText(text, schema) is string number:
                return JsonExactNumber.TryParse(number, out value);
            default:
                return false;
        }
    }

    /// <summary>Whether an integer is written in base ten without separators, so its text means the same in every schema.</summary>
    internal static bool IsPlainDecimal(ReadOnlySpan<char> text, YamlSchema schema) {
        ReadOnlySpan<char> digits = text.Length > 0 && text[0] is '-' or '+' ? text.Slice(1) : text;
        if (digits.Length == 0 || (schema == YamlSchema.Yaml11 && digits.Length > 1 && digits[0] == '0')) return false;
        foreach (char digit in digits) {
            if (digit is < '0' or > '9') return false;
        }
        return true;
    }

    /// <summary>Compares finite values exactly and preserves equality for the YAML infinity and NaN spellings.</summary>
    internal static bool ExactNumbersEqual(YamlScalar left, YamlScalar right) =>
        ExactNumbersEqual(left, right.ValueSpan, right.NumericSchema, right.Kind);

    internal static bool ExactNumbersEqual(YamlScalar left, ReadOnlySpan<char> right, YamlSchema rightSchema, YamlScalarKind rightKind) {
        bool parsedLeft = TryParseExactNumber(left, out JsonExactNumber leftValue);
        bool parsedRight = TryParseExactNumber(right, rightSchema, rightKind, out JsonExactNumber rightValue);
        if (parsedLeft || parsedRight) return parsedLeft && parsedRight && JsonExactNumber.Compare(leftValue, rightValue) == 0;
        if (left.Kind != rightKind) return false;
        if (left.Kind == YamlScalarKind.Float && TryReadSpecialNumber(left.ValueSpan, left.NumericSchema, out double leftSpecial)) {
            return TryReadSpecialNumber(right, rightSchema, out double rightSpecial) && leftSpecial.Equals(rightSpecial);
        }
        // Keep malformed numeric tags comparable by their original text without rounding a finite value to infinity or zero.
        return left.ValueSpan.SequenceEqual(right);
    }

    internal static bool TryReadSpecialNumber(ReadOnlySpan<char> text, YamlSchema schema, out double value) {
        value = 0;
        if (!IsFloat(text, schema)) return false;
        if (IsNaN(text)) {
            value = double.NaN;
            return true;
        }
        int start = text.Length > 0 && text[0] is '-' or '+' ? 1 : 0;
        if (!IsInfinity(text.Slice(start))) return false;
        value = text[0] == '-' ? double.NegativeInfinity : double.PositiveInfinity;
        return true;
    }

    /// <summary>Returns normalized number text for spellings that the schema accepts as float values.</summary>
    internal static string? GetFloatNumberText(ReadOnlySpan<char> text, YamlSchema schema) {
        if (IsFloat(text, schema)) return NormalizeFloatNumberText(text.ToString(), schema);
        // Native float reads also accept integer spellings in these schemas. YAML 1.1 lists 0 as its canonical float zero.
        if (schema is YamlSchema.Core or YamlSchema.Yaml11 && TryParseBigInteger(text, schema, out BigInteger integer)) {
            return integer.ToString(CultureInfo.InvariantCulture);
        }
        return null;
    }

    /// <summary>Removes YAML 1.1 digit separators and expresses sexagesimal floats as base-ten text.</summary>
    private static string NormalizeFloatNumberText(string number, YamlSchema schema) {
        if (schema != YamlSchema.Yaml11) return number;
        number = number.Replace("_", string.Empty);
        if (number.IndexOf(':') < 0) return number;

        bool negative = number[0] == '-';
        int start = number[0] is '+' or '-' ? 1 : 0;
        int dot = number.IndexOf('.', start);
        BigInteger whole = BigInteger.Zero;
        foreach (string group in number.Substring(start, dot - start).Split(':')) {
            whole = (whole * 60) + BigInteger.Parse(group, CultureInfo.InvariantCulture);
        }
        return (negative ? "-" : string.Empty) + whole.ToString(CultureInfo.InvariantCulture) + number.Substring(dot);
    }
}
