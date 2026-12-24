using System.Buffers.Binary;
using System.Buffers.Text;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Parses invariant UTF-8 numbers emitted by spreadsheet formats while preserving the
    /// general-purpose parser as a fallback for uncommon or high-precision representations.
    /// </summary>
    internal static class ExcelUtf8NumberParser {
        /// <summary>
        /// Parses a complete invariant UTF-8 double value.
        /// </summary>
        internal static bool TryParseDouble(ReadOnlySpan<byte> value, out double result) {
#if NET8_0_OR_GREATER
            // The two short forms take at most fifteen digits, so longer text goes straight to the long form.
            return (value.Length < 17 && (TryParseShortFixedPoint(value, out result) || TryParseCommonFixedPoint(value, out result)))
                || TryParseLongFixedPoint(value, out result)
                || (Utf8Parser.TryParse(value, out result, out int consumed) && consumed == value.Length);
#else
            // The short form leans on Utf8Parser, which is slow here; the common form covers it. System.Memory's
            // Utf8Parser rounds some long texts to a neighbouring double, so the rest goes to the correct parser.
            return TryParseCommonFixedPoint(value, out result) || TryParseAscii(value, out result);
#endif
        }

#if !NET8_0_OR_GREATER
        [ThreadStatic] private static byte[]? t_scratch;

        private static bool TryParseAscii(ReadOnlySpan<byte> value, out double result) {
            byte[] buffer = value.Length <= 64 ? t_scratch ??= new byte[64] : new byte[value.Length];
            value.CopyTo(buffer);
            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParseAscii(buffer, 0, value.Length, out result);
        }
#endif

#if NET8_0_OR_GREATER
        /// <summary>Parses common integers and one/two-place decimals using bounded exact mantissas.</summary>
        private static bool TryParseShortFixedPoint(ReadOnlySpan<byte> value, out double result) {
            result = 0;
            if (value.IsEmpty || value.Length > 17) return false;
            bool negative = value[0] == (byte)'-';
            if (negative || value[0] == (byte)'+') value = value.Slice(1);
            if (value.IsEmpty || (uint)(value[0] - (byte)'0') > 9) return false;

            if (value.Length <= 8 && TryParseUnsignedDigits(value, out uint shortInteger)) {
                result = negative ? -(double)shortInteger : shortInteger;
                return true;
            }

            int places = value.Length >= 2 && value[value.Length - 2] == (byte)'.' ? 1
                : value.Length >= 3 && value[value.Length - 3] == (byte)'.' ? 2 : 0;
            ReadOnlySpan<byte> whole = places == 0 ? value : value.Slice(0, value.Length - places - 1);
            if (!Utf8Parser.TryParse(whole, out ulong integer, out int consumed, 'D')
                || consumed != whole.Length) return false;
            ulong fraction = 0;
            ulong scale = 1;
            ulong maximumWhole = 999_999_999_999_999;
            if (places != 0) {
                uint last = (uint)(value[value.Length - 1] - (byte)'0');
                if (last > 9) return false;
                fraction = last;
                scale = 10;
                maximumWhole = 99_999_999_999_999;
                if (places == 2) {
                    uint first = (uint)(value[value.Length - 2] - (byte)'0');
                    if (first > 9) return false;
                    fraction += first * 10;
                    scale = 100;
                    maximumWhole = 9_999_999_999_999;
                }
            }
            if (integer > maximumWhole) return false;
            double parsed = integer * scale + fraction;
            if (places != 0) parsed /= scale;
            result = negative ? -parsed : parsed;
            return true;
        }

        private static bool TryParseUnsignedDigits(ReadOnlySpan<byte> digits, out uint result) {
            result = 0;
            foreach (byte character in digits) {
                uint digit = (uint)(character - (byte)'0');
                if (digit > 9) return false;
                result = result * 10 + digit;
            }
            return true;
        }
#endif

        /// <summary>
        /// Parses the common fixed-point form without entering the general-purpose floating-point
        /// parser. The conservative bounds keep the integer mantissa exactly representable.
        /// </summary>
        internal static bool TryParseCommonFixedPoint(ReadOnlySpan<byte> value, out double result) {
            result = 0;
            if (value.IsEmpty) {
                return false;
            }

            int index = 0;
            bool negative = value[0] == (byte)'-';
            if (negative || value[0] == (byte)'+') {
                index++;
                if (index == value.Length) {
                    return false;
                }
            }

            // A nonzero leading digit leaves room for at most fifteen digits and
            // one point. Longer literals already require the general parser.
            if (value.Length - index > 16 && value[index] is >= (byte)'1' and <= (byte)'9') {
                return false;
            }

            ulong mantissa = 0;
            int significantDigits = 0;
            int fractionalDigits = 0;
            bool hasDigit = false;
            bool hasDecimalPoint = false;
            for (; index < value.Length; index++) {
                byte current = value[index];
                if (current == (byte)'.') {
                    if (hasDecimalPoint) {
                        return false;
                    }

                    hasDecimalPoint = true;
                    continue;
                }

                uint digit = (uint)(current - (byte)'0');
                if (digit > 9) {
                    return false;
                }

                hasDigit = true;
                if (mantissa != 0 || digit != 0) {
                    significantDigits++;
                    if (significantDigits > 15) {
                        return false;
                    }
                }

                mantissa = (mantissa * 10) + digit;
                if (hasDecimalPoint && ++fractionalDigits > 22) {
                    return false;
                }
            }

            if (!hasDigit) {
                return false;
            }

            double parsed = mantissa;
            if (fractionalDigits != 0) {
                parsed /= PowerOfTen(fractionalDigits);
            }

            result = negative ? -parsed : parsed;
            return true;
        }

#if NET8_0_OR_GREATER
        /// <summary>
        /// Parses fixed-point literals of up to nineteen digits, the form most date-time serials and full-precision
        /// doubles have. The quotient and its remainder are computed exactly enough to know the nearest double; a
        /// literal too close to a rounding boundary is left to the general parser.
        /// </summary>
        private static bool TryParseLongFixedPoint(ReadOnlySpan<byte> value, out double result) {
            result = 0;
            bool negative = value.Length > 0 && value[0] == (byte)'-';
            int index = negative ? 1 : 0;
            if (value.Length - index is < 2 or > 24) return false;

            ulong mantissa = 0;
            int significantDigits = 0;
            int point = -1;
            for (; index < value.Length; index++) {
                uint digit = (uint)(value[index] - (byte)'0');
                if (digit > 9) {
                    if (value[index] != (byte)'.' || point >= 0) return false;
                    point = index;
                    // Serials have eight or more places, and one step replaces eight multiplications in a row.
                    if (mantissa is > 0 and < 100_000_000 && value.Length - index > 8
                        && TryParseEightDigits(value.Slice(index + 1), out uint digits)) {
                        mantissa = mantissa * 100_000_000 + digits;
                        significantDigits += 8;
                        index += 8;
                    }
                    continue;
                }
                if ((mantissa | digit) != 0 && ++significantDigits > 19) return false;
                mantissa = mantissa * 10 + digit;
            }
            int scale = point < 0 ? 0 : value.Length - point - 1;
            if (mantissa == 0 || scale > 22) return false;

            // mantissa = high + low and high = quotient * divisor + remainder hold exactly.
            double high = mantissa;
            double parsed = high;
            if (scale != 0) {
                double low = (long)(mantissa - (ulong)high);
                double divisor = PowerOfTen(scale);
                double quotient = high / divisor;
                double remainder = Math.FusedMultiplyAdd(-quotient, divisor, high);
                double correction = (remainder + low) / divisor;
                parsed = quotient + correction;
                // The rounded-off part is exact. The correction's own error is below 2^-49 units in the last
                // place, so the sum is the nearest double unless that part comes this close to half a unit.
                double roundedOff = correction - (parsed - quotient);
                long bits = BitConverter.DoubleToInt64Bits(parsed);
                double unit = BitConverter.Int64BitsToDouble(bits + 1) - parsed;
                if ((bits & 0xF_FFFF_FFFF_FFFF) == 0 || Math.Abs(roundedOff) > unit * 0.499999) return false;
            }
            result = negative ? -parsed : parsed;
            return true;
        }

        /// <summary>Combines eight ASCII digits pairwise: digits to pairs, pairs to fours, fours to the value.</summary>
        private static bool TryParseEightDigits(ReadOnlySpan<byte> text, out uint value) {
            ulong digits = BinaryPrimitives.ReadUInt64LittleEndian(text) - 0x3030303030303030UL;
            value = 0;
            // A byte outside 0 to 9 sets a high bit in itself or after adding 0x76.
            if (((digits | (digits + 0x7676767676767676UL)) & 0x8080808080808080UL) != 0) return false;
            digits = digits * 10 + (digits >> 8) & 0x00FF00FF00FF00FFUL;
            digits = digits * 100 + (digits >> 16) & 0x0000FFFF0000FFFFUL;
            value = (uint)(digits * 10_000 + (digits >> 32));
            return true;
        }
#endif

        /// <summary>
        /// Rounds bounded fixed-point literals with tails far from a fifteen-digit midpoint,
        /// preserving the ordinary double-to-decimal coefficient, sign and scale.
        /// </summary>
        internal static bool TryParseRoundedFixedPointDecimal(ReadOnlySpan<byte> token, out decimal value) {
            value = default;
            if (token.IsEmpty) return false;
            bool negative = token[0] == (byte)'-';
            int index = negative ? 1 : 0;
            if (token.Length <= (negative ? 17 : 16) || token.Length > (negative ? 20 : 19)
                || (uint)(token[index] - (byte)'1') > 8) return false;

            ulong prefix = 0;
            int digits = 0, scale = 0, firstDropped = -1;
            bool point = false;
            for (; index < token.Length; index++) {
                uint digit = (uint)(token[index] - (byte)'0');
                if (digit <= 9) {
                    if (++digits > 18) return false;
                    if (digits <= 15) prefix = prefix * 10 + digit;
                    else if (digits == 16) firstDropped = (int)digit;
                    if (point) scale++;
                } else if (token[index] == (byte)'.' && !point && digits > 0 && index < token.Length - 1) {
                    point = true;
                } else return false;
            }

            // These tails are at least 0.4 units from a fifteen-digit midpoint.
            // Within these bounds, binary parsing and decimal scaling together
            // introduce less than 0.334 units of rounding error.
            if (digits <= 15 || firstDropped is not (0 or 9)) return false;
            scale -= digits - 15;
            if (scale < 0) return false;
            if (firstDropped == 9) prefix++;
            while (scale > 0 && prefix % 10 == 0) {
                prefix /= 10;
                scale--;
            }
            value = new decimal(unchecked((int)prefix), (int)(prefix >> 32), 0, negative, (byte)scale);
            return true;
        }

        internal static double PowerOfTen(int exponent) => exponent switch {
            1 => 1e1,
            2 => 1e2,
            3 => 1e3,
            4 => 1e4,
            5 => 1e5,
            6 => 1e6,
            7 => 1e7,
            8 => 1e8,
            9 => 1e9,
            10 => 1e10,
            11 => 1e11,
            12 => 1e12,
            13 => 1e13,
            14 => 1e14,
            15 => 1e15,
            16 => 1e16,
            17 => 1e17,
            18 => 1e18,
            19 => 1e19,
            20 => 1e20,
            21 => 1e21,
            _ => 1e22
        };
    }
}
