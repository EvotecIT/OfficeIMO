using System.Globalization;
using System.Numerics;

namespace OfficeIMO.Json;

/// <summary>
/// An exact decimal number, its significant digits × 10^<see cref="Exponent"/>, normalized so equal values have equal
/// fields. It lets comparisons, equality and <c>multipleOf</c> work on numbers beyond <see cref="decimal"/> and
/// <see cref="double"/> precision without loss. The digits stay text, so reading and writing a number takes time in
/// proportion to its length however long it is.
/// </summary>
internal readonly struct JsonExactNumber {
    private const int MaxSignificantExponentDigits = 9;

    // Without leading or trailing zeros; null for zero.
    private readonly string? _digits;

    private JsonExactNumber(string? digits, int exponent, int sign) {
        _digits = digits;
        Exponent = exponent;
        Sign = sign;
    }

    /// <summary>-1, 0 or 1.</summary>
    public int Sign { get; }
    public int Exponent { get; }
    /// <summary>The number of significant decimal digits; 1 for zero.</summary>
    public int Digits => _digits?.Length ?? 1;

    public bool IsInteger => Sign == 0 || Exponent >= 0;

    /// <summary>Parses <c>[+-]digits[.digits][(e|E)[+-]digits]</c>; returns false for other text or exponents beyond nine significant digits.</summary>
    public static bool TryParse(string text, out JsonExactNumber number) {
        number = default;
        int i = 0;
        bool negative = false;
        if (i < text.Length && (text[i] == '-' || text[i] == '+')) negative = text[i++] == '-';
        int whole = i;
        while (i < text.Length && IsDigit(text[i])) i++;
        int wholeEnd = i, fraction = i;
        if (i < text.Length && text[i] == '.') {
            fraction = ++i;
            while (i < text.Length && IsDigit(text[i])) i++;
        }
        int fractionLength = i - fraction;
        if (wholeEnd == whole && fractionLength == 0) return false;
        long exponent = 0;
        if (i < text.Length && (text[i] == 'e' || text[i] == 'E')) {
            i++;
            bool negativeExponent = false;
            if (i < text.Length && (text[i] == '-' || text[i] == '+')) negativeExponent = text[i++] == '-';
            int start = i;
            while (i < text.Length && text[i] == '0') i++;
            int significantStart = i;
            while (i < text.Length && IsDigit(text[i])) {
                if (i - significantStart >= MaxSignificantExponentDigits) return false;
                exponent = exponent * 10 + (text[i++] - '0');
            }
            if (i == start) return false;
            if (negativeExponent) exponent = -exponent;
        }
        if (i != text.Length) return false;
        exponent -= fractionLength;
        string digits = fractionLength == 0 ? text : text.Substring(whole, wholeEnd - whole) + text.Substring(fraction, fractionLength);
        // Normalize: no leading zeros, no trailing zeros (they move into the exponent).
        int first = fractionLength == 0 ? whole : 0, end = fractionLength == 0 ? wholeEnd : digits.Length;
        while (first < end && digits[first] == '0') first++;
        if (first == end) return true;
        while (digits[end - 1] == '0') {
            end--;
            exponent++;
        }
        if (exponent > int.MaxValue / 2 || exponent < int.MinValue / 2) return false;
        number = new JsonExactNumber(digits.Substring(first, end - first), (int)exponent, negative ? -1 : 1);
        return true;
    }

    public static JsonExactNumber FromInt64(long value) {
        TryParse(value.ToString(CultureInfo.InvariantCulture), out JsonExactNumber number);
        return number;
    }

    public static int Compare(JsonExactNumber left, JsonExactNumber right) {
        if (left.Sign != right.Sign) return left.Sign.CompareTo(right.Sign);
        if (left.Sign == 0) return 0;
        // Same sign: compare orders of magnitude first. Digits have no trailing zeros, so at the same magnitude the text
        // orders the values: a number that continues past the other's last digit is the larger one.
        long leftMagnitude = (long)left.Digits + left.Exponent, rightMagnitude = (long)right.Digits + right.Exponent;
        int order = leftMagnitude != rightMagnitude ? leftMagnitude.CompareTo(rightMagnitude) : Math.Sign(string.CompareOrdinal(left._digits, right._digits));
        return order * left.Sign;
    }

    /// <summary>
    /// Returns whether the value is an integer multiple of a non-zero divisor, exactly, without building powers of ten
    /// as large as the gap between their exponents.
    /// </summary>
    public static bool IsMultipleOf(JsonExactNumber value, JsonExactNumber divisor) {
        if (divisor.Sign == 0) throw new ArgumentOutOfRangeException(nameof(divisor));
        if (value.Sign == 0) return true;
        long gap = (long)value.Exponent - divisor.Exponent;
        // The divisor's digits × 10^-gap would have to divide the value's digits, which do not end in zero.
        if (gap < 0) return false;
        // The divisor b must divide digits × 10^gap: what b keeps after removing common factors with the digits may hold
        // only 2s and 5s, each at most gap times.
        BigInteger b = BigInteger.Parse(divisor._digits!, NumberStyles.None, CultureInfo.InvariantCulture);
        BigInteger rest = b / BigInteger.GreatestCommonDivisor(Remainder(value._digits!, b), b);
        long twos = 0, fives = 0;
        while (rest.IsEven) {
            rest /= 2;
            twos++;
        }
        while ((rest % 5).IsZero) {
            rest /= 5;
            fives++;
        }
        return rest.IsOne && twos <= gap && fives <= gap;
    }

    /// <summary>Divides digits of any length in steps, so the time grows with the length rather than its square.</summary>
    private static BigInteger Remainder(string digits, BigInteger divisor) {
        const int Step = 18;
        BigInteger remainder = BigInteger.Zero;
        for (int start = 0; start < digits.Length; start += Step) {
            long part = 0, scale = 1;
            for (int i = start; i < digits.Length && i < start + Step; i++) {
                part = part * 10 + (digits[i] - '0');
                scale *= 10;
            }
            remainder = (remainder * scale + part) % divisor;
        }
        return remainder;
    }

    public override int GetHashCode() => (_digits is null ? 0 : StringComparer.Ordinal.GetHashCode(_digits)) ^ Exponent * 397 ^ Sign;

    public bool TryToDecimal(out decimal value) {
        value = 0;
        if (Digits > 29 || Exponent > 28 || Exponent < -28 - Digits) return false;
        if (!decimal.TryParse(ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out value)) return false;
        return TryParse(value.ToString(CultureInfo.InvariantCulture), out JsonExactNumber roundTrip) && Compare(roundTrip, this) == 0;
    }

    public double ToDouble() {
        OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out double value);
        return value;
    }

    /// <summary>Formats the number as JSON: plain digits for moderate exponents, otherwise scientific notation.</summary>
    public override string ToString() {
        if (_digits is not { } digits) return "0";
        string sign = Sign < 0 ? "-" : string.Empty;
        if (Exponent >= 0 && Exponent <= 21) return sign + digits + new string('0', Exponent);
        if (Exponent < 0 && -Exponent < digits.Length) return sign + digits.Substring(0, digits.Length + Exponent) + "." + digits.Substring(digits.Length + Exponent);
        if (Exponent < 0 && -Exponent - digits.Length < 6) return sign + "0." + new string('0', -Exponent - digits.Length) + digits;
        string mantissa = digits.Length == 1 ? digits : digits.Substring(0, 1) + "." + digits.Substring(1);
        long scientific = (long)Exponent + digits.Length - 1;
        return sign + mantissa + "e" + (scientific >= 0 ? "+" : string.Empty) + scientific.ToString(CultureInfo.InvariantCulture);
    }

    private static bool IsDigit(char c) => c >= '0' && c <= '9';
}
