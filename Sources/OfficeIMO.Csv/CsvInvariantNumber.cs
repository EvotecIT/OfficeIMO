#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace OfficeIMO.Csv;

/// <summary>
/// Reads plain invariant numbers (an optional sign, digits and an optional decimal point) from UTF-8 or UTF-16
/// text. Every method returns false for any other spelling and for values it cannot represent exactly, which the
/// framework parsers then read, so results never differ from theirs.
/// </summary>
internal static class CsvInvariantNumber
{
    // Nineteen decimal digits always fit an unsigned 64-bit significand.
    private const int MaximumDigits = 19;
    private const ulong MaximumExactDouble = 1UL << 53;

    private static ReadOnlySpan<double> PowersOfTen =>
    [
        1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19
    ];

    /// <summary>
    /// Parses a double whose significand and power of ten are both exact doubles, so the single division is
    /// correctly rounded.
    /// </summary>
    internal static bool TryParse<TChar>(ReadOnlySpan<TChar> text, out double value) where TChar : unmanaged
    {
        if (!TryRead(text, out ulong significand, out int scale, out bool negative) || significand > MaximumExactDouble)
        {
            value = 0;
            return false;
        }

        double magnitude = significand;
        if (scale != 0) magnitude /= PowersOfTen[scale];
        value = negative ? -magnitude : magnitude;
        return true;
    }

    /// <summary>Parses a decimal and keeps its scale, so <c>1.50</c> stays <c>1.50</c>.</summary>
    internal static bool TryParse<TChar>(ReadOnlySpan<TChar> text, out decimal value) where TChar : unmanaged
    {
        if (!TryRead(text, out ulong significand, out int scale, out bool negative) || (negative && significand == 0))
        {
            value = 0;
            return false;
        }

        value = new decimal((int)(uint)significand, (int)(uint)(significand >> 32), 0, negative, (byte)scale);
        return true;
    }

    internal static bool TryParse<TChar>(ReadOnlySpan<TChar> text, out long value) where TChar : unmanaged
    {
        if (!TryRead(text, out ulong significand, out int scale, out bool negative) || scale != 0 || significand > long.MaxValue)
        {
            value = 0;
            return false;
        }

        value = negative ? -(long)significand : (long)significand;
        return true;
    }

    internal static bool TryParse<TChar>(ReadOnlySpan<TChar> text, out int value) where TChar : unmanaged
    {
        if (!TryParse(text, out long number) || number != (int)number)
        {
            value = 0;
            return false;
        }

        value = (int)number;
        return true;
    }

    private static bool TryRead<TChar>(ReadOnlySpan<TChar> text, out ulong significand, out int scale, out bool negative)
        where TChar : unmanaged
    {
        ulong digits = 0;
        int point = -1;
        int length = text.Length;
        int index = 0;
        significand = 0;
        scale = 0;
        negative = false;
        // One sign, one decimal point and the digits.
        if (length == 0 || length > MaximumDigits + 2) return false;

        ref TChar source = ref MemoryMarshal.GetReference(text);
        uint first = CodeUnit(ref source, 0);
        if (first is '-' or '+')
        {
            negative = first == '-';
            index = 1;
        }

        int start = index;
        for (; index < length; index++)
        {
            uint current = CodeUnit(ref source, index);
            uint digit = current - '0';
            if (digit <= 9)
            {
                digits = digits * 10 + digit;
                continue;
            }

            if (current != '.' || point >= 0) return false;
            point = index;
        }

        int digitCount = length - start - (point >= 0 ? 1 : 0);
        if (digitCount is 0 or > MaximumDigits) return false;
        significand = digits;
        scale = point >= 0 ? length - point - 1 : 0;
        return true;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static uint CodeUnit<TChar>(ref TChar source, int index) where TChar : unmanaged =>
        Unsafe.SizeOf<TChar>() == 1
            ? Unsafe.As<TChar, byte>(ref Unsafe.Add(ref source, index))
            : Unsafe.As<TChar, ushort>(ref Unsafe.Add(ref source, index));
}
#endif
