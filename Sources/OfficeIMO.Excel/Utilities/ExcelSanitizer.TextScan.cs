using System.Runtime.CompilerServices;
#if NET8_0_OR_GREATER
using System.Numerics;
using System.Runtime.InteropServices;
#endif

namespace OfficeIMO.Excel.Utilities;

internal static partial class ExcelSanitizer {
    /// <summary>
    /// Returns the next character that writing cell text may change, or -1: XML text escapes, carriage returns, invalid
    /// controls, underscores, surrogates and U+FFFE/U+FFFF. Tabs and line feeds are written as they are.
    /// </summary>
#if NET8_0_OR_GREATER
    // Optimized at once: a short-lived process would otherwise run the vector loop unoptimized for every cell.
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
#endif
    internal static int IndexOfRewrittenText(string value, int index) {
#if NET8_0_OR_GREATER
        if (value.Length - index >= Vector<ushort>.Count) {
            ref ushort text = ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(value.AsSpan()));
            int last = value.Length - Vector<ushort>.Count;
            for (; index <= last; index += Vector<ushort>.Count) {
                if (HasRewrittenText(Vector.LoadUnsafe(ref text, (nuint)index))) break;
            }
            // The last vector overlaps the one before it, so no characters are left over.
            if (index > last && !HasRewrittenText(Vector.LoadUnsafe(ref text, (nuint)last))) return -1;
        }
#endif
        for (; index < value.Length; index++) {
            if (MayBeRewritten(value[index])) return index;
        }
        return -1;
    }

#if NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool HasRewrittenText(Vector<ushort> characters) =>
        (Vector.LessThan(characters, new Vector<ushort>(' '))
                & ~(Vector.Equals(characters, new Vector<ushort>('\n')) | Vector.Equals(characters, new Vector<ushort>('\t')))
            | Vector.Equals(characters, new Vector<ushort>('&'))
            | Vector.Equals(characters, new Vector<ushort>('<'))
            | Vector.Equals(characters, new Vector<ushort>('>'))
            | Vector.Equals(characters, new Vector<ushort>('_'))
            | Vector.LessThan(characters - new Vector<ushort>(0xD800), new Vector<ushort>(0x0800))
            | Vector.GreaterThanOrEqual(characters, new Vector<ushort>(0xFFFE))) != Vector<ushort>.Zero;
#endif

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static bool MayBeRewritten(char value) =>
        // Lowercase letters and most other scripts need only the first comparison.
        (uint)(value - '`') >= 0xD800 - '`' && (value < ' ' ? value != '\n' && value != '\t'
            : value is '&' or '<' or '>' or '_' || value >= '\uD800' && (value <= '\uDFFF' || value >= '\uFFFE'));

    /// <summary>
    /// Whether the character found by <see cref="IndexOfRewrittenText"/> is written as it is, and how many characters that
    /// covers. An underscore is not when it starts a literal _xHHHH_ token, or may start one once a control is removed.
    /// </summary>
    internal static bool IsPlainTextAt(string value, int index, out int length) {
        length = 1;
        char current = value[index];
        if (current == '_') {
            for (int next = index + 1; next < value.Length && next < index + 7; next++) {
                if (value[next] < ' ' && value[next] is not ('\t' or '\n' or '\r')) return false;
            }
            return !IsXStringEscape(value, index, encoding: true);
        }
        if (!char.IsHighSurrogate(current) || index + 1 == value.Length || !char.IsLowSurrogate(value[index + 1])) return false;
        length = 2;
        return true;
    }
}
