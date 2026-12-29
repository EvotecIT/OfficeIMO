using System.Numerics;

namespace OfficeIMO.Data.Arrow;

/// <summary>Checks the final Arrow coefficient and removes representation-only excess scale.</summary>
internal static class ArrowDecimalValue {
    private const int MaximumDecimalScale = 28;
    // The widest Arrow coefficient, 256 bits, has 77 digits.
    private const int MaximumTrailingZeros = 76;
    private static readonly BigInteger MaximumDecimalCoefficient = new(decimal.MaxValue);
    private static readonly BigInteger[] PowersOfTen = CreatePowersOfTen();

    internal static decimal NormalizeExact(decimal value, int ordinal, int scale, int precision, BigInteger precisionLimit) {
        Span<int> bits = stackalloc int[4];
        decimal.GetBits(value, bits);
        int sourceScale = (bits[3] >> 16) & 0xff;
        if (sourceScale > scale) {
            decimal normalized = decimal.Round(value, scale, MidpointRounding.ToEven);
            if (normalized != value) {
                throw new InvalidDataException(
                    $"Decimal value in column {ordinal} cannot be represented exactly with Arrow scale {scale}. " +
                    "Increase ArrowReaderOptions.DecimalScale to preserve the value.");
            }
            value = normalized;
            decimal.GetBits(value, bits);
            sourceScale = (bits[3] >> 16) & 0xff;
        }

        BigInteger coefficient = new BigInteger((uint)bits[0]) +
            (new BigInteger((uint)bits[1]) << 32) + (new BigInteger((uint)bits[2]) << 64);
        coefficient *= PowersOfTen[scale - sourceScale];
        if (coefficient >= precisionLimit) {
            throw new InvalidDataException(
                $"Decimal value in column {ordinal} exceeds Arrow precision {precision} at scale {scale}.");
        }
        return value;
    }

    /// <summary>Converts a little-endian coefficient without rounding, dropping zeros at its end only when it needs the room.</summary>
    /// <exception cref="OverflowException">The value has more digits than a decimal holds.</exception>
    internal static decimal ToDecimalExact(ReadOnlySpan<byte> coefficientBytes, int scale) {
        var coefficient = new BigInteger(coefficientBytes);
        if (coefficient.IsZero) return decimal.Zero;
        // The scale comes from the data, so refuse one that can't fit before doing work in proportion to it.
        if (scale < -MaximumDecimalScale || scale > MaximumDecimalScale + MaximumTrailingZeros) throw TooManyDigits();
        if (scale < 0) {
            coefficient *= BigInteger.Pow(10, -scale);
            scale = 0;
        }

        while (scale > MaximumDecimalScale || (scale > 0 && BigInteger.Abs(coefficient) > MaximumDecimalCoefficient)) {
            coefficient = BigInteger.DivRem(coefficient, 10, out BigInteger digit);
            if (!digit.IsZero) throw TooManyDigits();
            scale--;
        }

        Span<int> bits = stackalloc int[4];
        decimal.GetBits((decimal)BigInteger.Abs(coefficient), bits);
        return new decimal(bits[0], bits[1], bits[2], coefficient.Sign < 0, (byte)scale);
    }

    private static OverflowException TooManyDigits() => new("The value has more digits than a decimal holds.");

    private static BigInteger[] CreatePowersOfTen() {
        var powers = new BigInteger[39];
        powers[0] = BigInteger.One;
        for (int i = 1; i < powers.Length; i++) powers[i] = powers[i - 1] * 10;
        return powers;
    }
}
