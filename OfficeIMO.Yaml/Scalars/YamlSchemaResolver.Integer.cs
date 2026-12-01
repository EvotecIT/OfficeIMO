using System.Numerics;

namespace OfficeIMO.Yaml;

internal static partial class YamlSchemaResolver {
    /// <summary>Parses an integer in the forms admitted by its schema, including magnitudes that exceed 64 bits.</summary>
    public static bool TryParseBigInteger(ReadOnlySpan<char> text, YamlSchema schema, out BigInteger value) {
        value = default;
        if (schema == YamlSchema.Failsafe) return false;
        if (TryParseInt64(text, schema, out long small)) {
            value = small;
            return true;
        }
        if (!IsInteger(text, schema)) return false;

        bool negative = text[0] == '-';
        ReadOnlySpan<char> digits = text[0] is '-' or '+' ? text.Slice(1) : text;
        if (!TryParseIntegerMagnitude(digits, schema, out value)) return false;
        if (negative) value = -value;
        return true;
    }

    private static bool TryParseIntegerMagnitude(ReadOnlySpan<char> digits, YamlSchema schema, out BigInteger value) {
        if (digits.Length > 2 && digits[0] == '0') {
            int bitsPerDigit = digits[1] switch { 'b' => 1, 'o' => 3, 'x' => 4, _ => 0 };
            if (bitsPerDigit != 0) return TryParseBitDigits(digits.Slice(2), bitsPerDigit, out value);
        }
        if (schema == YamlSchema.Yaml11) {
            if (digits.Length > 1 && digits[0] == '0') return TryParseBitDigits(digits.Slice(1), 3, out value);
            if (digits.IndexOf(':') >= 0) {
                var parts = new SexagesimalParts(digits);
                parts.MoveNext();
                if (!TryParseBigDecimal(parts.Current, out value)) return false;
                while (parts.MoveNext()) {
                    if (!TryParseUnsigned(parts.Current, 10, out ulong part)) return false;
                    value = value * 60 + part;
                }
                return true;
            }
        }
        return TryParseBigDecimal(digits, out value);
    }

    private static bool TryParseBigDecimal(ReadOnlySpan<char> digits, out BigInteger value) =>
        BigInteger.TryParse(digits.ToString().Replace("_", string.Empty), NumberStyles.None, CultureInfo.InvariantCulture, out value);

    private static bool TryParseBitDigits(ReadOnlySpan<char> digits, int bitsPerDigit, out BigInteger value) {
        // Pack the already validated binary, octal or hex digits in one pass. The last byte keeps the magnitude unsigned.
        byte[] bytes = new byte[(int)(((long)digits.Length * bitsPerDigit + 7) / 8) + 1];
        int packed = 0, bitCount = 0, written = 0;
        for (int i = digits.Length - 1; i >= 0; i--) {
            if (digits[i] == '_') continue;
            packed |= YamlChars.HexValue(digits[i]) << bitCount;
            bitCount += bitsPerDigit;
            if (bitCount < 8) continue;
            bytes[written++] = (byte)packed;
            packed >>= 8;
            bitCount -= 8;
        }
        if (bitCount > 0) bytes[written] = (byte)packed;
        value = new BigInteger(bytes);
        return written > 0 || bitCount > 0;
    }
}
