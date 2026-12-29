using System.Runtime.CompilerServices;
#if NET8_0_OR_GREATER
using System.Numerics;
using System.Runtime.InteropServices;
#endif

namespace OfficeIMO.Excel.Utilities;

internal static partial class ExcelSanitizer {
#if NET8_0_OR_GREATER
    // Rewritten characters often stand close together, so the next few are looked at one by one first.
    private const int NearbyCharacters = 16;
#endif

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
        if (value.Length - index > NearbyCharacters + Vector<ushort>.Count) {
            for (int end = index + NearbyCharacters; index < end; index++) {
                if (MayBeRewritten(value[index])) return index;
            }
            ref ushort text = ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(value.AsSpan()));
            for (int last = value.Length - Vector<ushort>.Count; index <= last; index += Vector<ushort>.Count) {
                Vector<ushort> characters = Vector.LoadUnsafe(ref text, (nuint)index);
                Vector<ushort> found = Vector.LessThan(characters, new Vector<ushort>(' '))
                        & ~(Vector.Equals(characters, new Vector<ushort>('\n')) | Vector.Equals(characters, new Vector<ushort>('\t')))
                    | Vector.Equals(characters, new Vector<ushort>('&'))
                    | Vector.Equals(characters, new Vector<ushort>('<'))
                    | Vector.Equals(characters, new Vector<ushort>('>'))
                    | Vector.Equals(characters, new Vector<ushort>('_'))
                    | Vector.LessThan(characters - new Vector<ushort>(0xD800), new Vector<ushort>(0x0800))
                    | Vector.GreaterThanOrEqual(characters, new Vector<ushort>(0xFFFE));
                if (found != Vector<ushort>.Zero) break;
            }
        }
#endif
        for (; index < value.Length; index++) {
            if (MayBeRewritten(value[index])) return index;
        }
        return -1;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static bool MayBeRewritten(char value) =>
        value < ' ' ? value != '\n' && value != '\t'
            : value is '&' or '<' or '>' or '_' || value >= '\uD800' && (value <= '\uDFFF' || value >= '\uFFFE');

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
