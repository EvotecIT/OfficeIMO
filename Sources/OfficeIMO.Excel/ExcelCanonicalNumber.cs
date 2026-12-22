using System.Runtime.CompilerServices;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Reads number text that <see cref="InvariantNumberText.Get(double)"/> writes back character for character, so a cell
    /// can keep the number alone and spell it only when its text is asked for.
    /// </summary>
    internal static class ExcelCanonicalNumber {
        private static readonly double[] PowersOfTen = {
            1D, 1E1, 1E2, 1E3, 1E4, 1E5, 1E6, 1E7, 1E8, 1E9, 1E10, 1E11, 1E12, 1E13, 1E14, 1E15
        };

        /// <summary>
        /// Reads the number that starts at <paramref name="position"/> and ends before the first byte that is not part of it:
        /// a plain decimal of at most 15 significant digits without redundant zeros, exponent or plus sign. Such a decimal is
        /// the shortest text of the double it names, and dividing its digits by a power of ten rounds once, so the result is
        /// the double a full parse gives. Any other spelling returns false.
        /// </summary>
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        internal static bool TryReadPrefix(ReadOnlySpan<byte> text, int position, out double value, out int end) {
            value = 0D;
            end = position;
            bool negative = (uint)position < (uint)text.Length && text[position] == (byte)'-';
            if (negative) position++;
            int first = position;
            long digits = 0L;
            int digit;
            while ((uint)position < (uint)text.Length && (uint)(digit = text[position] - '0') <= 9U) {
                digits = digits * 10L + digit;
                // Sixteen digits still fit a long; the length check below refuses them.
                if (++position - first > 15) return false;
            }
            int whole = position - first;
            if (whole == 0 || (whole > 1 && text[first] == (byte)'0')) return false;
            if ((uint)position >= (uint)text.Length || text[position] != (byte)'.') {
                // Negative zero would be written back as 0.
                if (negative && digits == 0L) return false;
                value = negative ? -digits : digits;
                end = position;
                return true;
            }

            int fraction = ++position;
            while ((uint)position < (uint)text.Length && (uint)(digit = text[position] - '0') <= 9U) {
                digits = digits * 10L + digit;
                if (++position - first > 16) return false;
            }
            int decimals = position - fraction;
            // A trailing zero is not the shortest spelling, and below 0.0001 the shortest one can have an exponent.
            if (decimals == 0 || text[position - 1] == (byte)'0') return false;
            double magnitude = digits / PowersOfTen[decimals];
            if (magnitude < 0.0001D) return false;
            value = negative ? -magnitude : magnitude;
            end = position;
            return true;
        }
    }
}
