using System.Globalization;

namespace OfficeIMO.Pdf;

internal static class PdfNumberFormatter {
    // Gradient coordinates may be tiny before an affine map magnifies them.
    // Preserve the double without exponent notation, which PDF reals forbid.
    internal static string PreciseOrRaw(double value) =>
        double.IsNaN(value) || double.IsInfinity(value) ? value.ToString(CultureInfo.InvariantCulture) : Precise(value);

    internal static string Precise(double value) {
        if (value == 0D) return "0";
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(nameof(value), "PDF numbers must be finite.");
        }
        // Rewritten objects carry coordinates such as 612 or 841.89, so short values skip the general formatter.
#if NET8_0_OR_GREATER
        // A value that is the nearest double to a decimal with at most six fraction digits and 15 significant
        // digits round-trips through exactly those digits, which is what "R" prints, so it is written from its
        // scaled integer form.
        double scaled = value * DecimalScales[6];
        if (scaled > -1E15D && scaled < 1E15D) {
            long units = (long)Math.Round(scaled);
            if (units != 0 && units / DecimalScales[6] == value) return FormatScaled(units, 6);
        }
#else
        // Whole numbers below 10^15 are their own digits.
        if (value > -1E15D && value < 1E15D && Math.Floor(value) == value) {
            return ((long)value).ToString(CultureInfo.InvariantCulture);
        }
#endif
        string text = OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture);
        int exponentAt = text.IndexOf('E');
        if (exponentAt < 0) exponentAt = text.IndexOf('e');
        if (exponentAt < 0) return text;
        bool negative = text[0] == '-';
        int start = negative ? 1 : 0;
        string mantissa = text.Substring(start, exponentAt - start);
        int point = mantissa.IndexOf('.');
        if (point < 0) point = mantissa.Length;
        string digits = mantissa.Replace(".", string.Empty);
#if NET6_0_OR_GREATER
        point += int.Parse(text.AsSpan(exponentAt + 1), NumberStyles.Integer, CultureInfo.InvariantCulture);
#else
        point += int.Parse(text.Substring(exponentAt + 1), NumberStyles.Integer, CultureInfo.InvariantCulture);
#endif
        string expanded = point <= 0 ? "0." + new string('0', -point) + digits
            : point >= digits.Length ? digits + new string('0', point - digits.Length)
            : digits.Insert(point, ".");
        return negative ? "-" + expanded : expanded;
    }

    /// <summary>Appends what <see cref="Precise"/> returns, without the string for ordinary coordinates.</summary>
    internal static StringBuilder AppendPrecise(this StringBuilder output, double value) {
        if (value != 0D) {
            double scaled = value * DecimalScales[6];
            if (scaled > -1E15D && scaled < 1E15D) {
                long units = (long)Math.Round(scaled);
                if (units != 0 && units / DecimalScales[6] == value) {
                    char[] buffer = _formatBuffer ??= new char[24];
                    int position = WriteScaled(units, 6, buffer);
                    return output.Append(buffer, position, buffer.Length - position);
                }
            }
        }
        return output.Append(Precise(value));
    }

    private static readonly double[] DecimalScales = { 1D, 10D, 100D, 1000D, 10000D, 100000D, 1000000D };

    /// <summary>
    /// Formats <paramref name="value"/> exactly as <c>value.ToString("0.###…", InvariantCulture)</c> with
    /// <paramref name="decimals"/> optional digits. A value that is the nearest double to a decimal with at most
    /// that many fraction digits and 15 significant digits is written from its integer scaled form; other values
    /// use the framework formatter. .NET Framework formats doubles slowly, and content streams are full of them.
    /// </summary>
    internal static string FixedDecimals(double value, int decimals) {
        if (BitConverter.DoubleToInt64Bits(value) == 0L) return "0";
        if (TryRound(value, decimals, out long rounded)) return FormatScaled(rounded, decimals);
        double scale = DecimalScales[decimals];
        double scaled = value * scale;
        if (scaled > -1E15D && scaled < 1E15D) {
            long units = (long)Math.Round(scaled);
            if (units != 0 && units / scale == value) {
                return FormatScaled(units, decimals);
            }
        }
        return value.ToString(FixedDecimalFormats[decimals], CultureInfo.InvariantCulture);
    }

    private static readonly string[] FixedDecimalFormats = { "0", "0.#", "0.##", "0.###", "0.####", "0.#####", "0.######" };

    [ThreadStatic] private static char[]? _formatBuffer;

    /// <summary>
    /// Rounds <paramref name="value"/> to a whole number of its last printed digit, as the framework formatter does
    /// after keeping 15 significant digits. The scaled value is off by far less than the margin kept around a half,
    /// so only near ties, results of zero and large values are left to the framework.
    /// </summary>
    private static bool TryRound(double value, int decimals, out long units) {
        double scaled = Math.Abs(value) * DecimalScales[decimals];
        units = 0;
        if (!(scaled < 1E11D)) return false;
        units = (long)scaled;
        double fraction = scaled - units;
        if (Math.Abs(fraction - 0.5D) < 0.001D) return false;
        if (fraction > 0.5D) units++;
        if (value < 0D) units = -units;
        return units != 0;
    }

#if NET8_0_OR_GREATER
    /// <summary>Writes what <see cref="FixedDecimals"/> returns, without the string.</summary>
    internal static bool TryFixedDecimals(double value, int decimals, Span<char> destination, out int written) {
        if (!TryRound(value, decimals, out long units)) {
            return value.TryFormat(destination, out written, FixedDecimalFormats[decimals], CultureInfo.InvariantCulture);
        }
        char[] buffer = _formatBuffer ??= new char[24];
        int position = WriteScaled(units, decimals, buffer);
        written = buffer.Length - position;
        return buffer.AsSpan(position).TryCopyTo(destination);
    }
#endif

    private static string FormatScaled(long units, int decimals) {
        char[] buffer = _formatBuffer ??= new char[24];
        int position = WriteScaled(units, decimals, buffer);
        return new string(buffer, position, buffer.Length - position);
    }

    /// <summary>Writes the digits at the end of <paramref name="buffer"/> and returns where they start.</summary>
    private static int WriteScaled(long units, int decimals, char[] buffer) {
        bool negative = units < 0;
        ulong magnitude = negative ? (ulong)(-units) : (ulong)units;
        int fraction = decimals;
        while (fraction > 0 && magnitude % 10UL == 0UL) {
            magnitude /= 10UL;
            fraction--;
        }

        // 15 integer digits, a point, up to six fraction digits, a sign and a leading zero.
        int position = buffer.Length;
        for (int digit = 0; digit < fraction; digit++) {
            buffer[--position] = (char)('0' + (int)(magnitude % 10UL));
            magnitude /= 10UL;
        }
        if (fraction > 0) buffer[--position] = '.';
        do {
            buffer[--position] = (char)('0' + (int)(magnitude % 10UL));
            magnitude /= 10UL;
        } while (magnitude != 0UL);
        if (negative) buffer[--position] = '-';
        return position;
    }
}
