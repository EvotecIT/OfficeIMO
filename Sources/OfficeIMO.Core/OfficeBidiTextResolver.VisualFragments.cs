using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeBidiTextResolver {
    private enum VisualFragmentKind : byte { Neutral, LeftToRight, RightToLeft, Number }

    /// <summary>
    /// Restores independently positioned fragments from their left-to-right visual order to logical order.
    /// Text within each fragment is already logical and remains unchanged. Letters, numbers and the neutral
    /// fragments between them get the levels of the bidirectional algorithm, and reversing the runs of each
    /// level then undoes the reordering that placed them.
    /// </summary>
    internal static T[] RestoreLogicalFragmentOrder<T>(IReadOnlyList<T> visualFragments,
        Func<T, string> getText, OfficeTextDirection baseDirection, CancellationToken token) {
        byte[] levels = ResolveVisualFragmentLevels(visualFragments, getText, baseDirection, afterArabicLetter: false, token);
        var result = new T[levels.Length];
        for (int index = 0; index < result.Length; index++) result[index] = visualFragments[index];
        ReverseVisualFragmentLevels(result, levels, token);
        return result;
    }

    /// <summary>
    /// Restores the logical text of glyphs painted from left to right. Brackets inside right-to-left text are
    /// mirrored when the source names their painted shape, which shows as a pair that closes before it opens.
    /// </summary>
    internal static string RestoreLogicalGlyphText(IReadOnlyList<string> visualGlyphs, OfficeTextDirection baseDirection,
        bool marksPrecedeLetters, bool afterArabicLetter = false, CancellationToken token = default) {
        visualGlyphs = JoinMarks(visualGlyphs, marksPrecedeLetters);
        byte[] levels = ResolveVisualFragmentLevels(visualGlyphs, static glyph => glyph, baseDirection, afterArabicLetter, token);
        var glyphs = new (string Text, bool RightToLeft)[levels.Length];
        for (int index = 0; index < glyphs.Length; index++) glyphs[index] = (visualGlyphs[index], (levels[index] & 1) == 1);
        ReverseVisualFragmentLevels(glyphs, levels, token);
        bool mirror = ClosesBeforeOpening(glyphs);
        var text = new StringBuilder();
        foreach ((string glyph, bool rightToLeft) in glyphs) text.Append(mirror && rightToLeft ? MirrorText(glyph) : glyph);
        return text.ToString();
    }

    /// <summary>
    /// Whether the marks of right-to-left text are painted before their letters. Shaping engines reverse the whole
    /// logical text, marks included, while other writers paint each letter and then its marks. A mark without a letter
    /// on one of its sides tells which; without one, the order of shaping engines is assumed.
    /// </summary>
    internal static bool PaintsMarksBeforeLetters(IReadOnlyList<string> visualGlyphs) {
        int before = 0, after = 0;
        bool letter = false;
        for (int index = 0; index < visualGlyphs.Count;) {
            if (!IsMark(visualGlyphs[index])) {
                letter = GetVisualFragmentKind(visualGlyphs[index]) == VisualFragmentKind.RightToLeft;
                index++;
                continue;
            }
            while (index < visualGlyphs.Count && IsMark(visualGlyphs[index])) index++;
            bool letterFollows = index < visualGlyphs.Count && GetVisualFragmentKind(visualGlyphs[index]) == VisualFragmentKind.RightToLeft;
            if (letterFollows && !letter) before++;
            else if (letter && !letterFollows) after++;
        }
        return after <= before;
    }

    // Marks stay with their letter when the letters change places.
    private static IReadOnlyList<string> JoinMarks(IReadOnlyList<string> glyphs, bool marksPrecedeLetters) {
        List<string>? joined = null;
        for (int index = 0; index < glyphs.Count;) {
            int end = index + 1;
            string text = glyphs[index];
            if (marksPrecedeLetters && IsMark(text)) {
                while (end < glyphs.Count && IsMark(glyphs[end])) end++;
                if (end < glyphs.Count && GetVisualFragmentKind(glyphs[end]) == VisualFragmentKind.RightToLeft) end++;
                text = string.Concat(glyphs.Skip(index).Take(end - index).Reverse());
            } else if (!marksPrecedeLetters && GetVisualFragmentKind(text) == VisualFragmentKind.RightToLeft) {
                while (end < glyphs.Count && IsMark(glyphs[end])) end++;
                if (end > index + 1) text = string.Concat(glyphs.Skip(index).Take(end - index));
            }
            if (end > index + 1 && joined == null) joined = glyphs.Take(index).ToList();
            joined?.Add(text);
            index = end;
        }
        return joined ?? glyphs;
    }

    private static bool IsMark(string text) {
        foreach (char character in text) {
            if (char.GetUnicodeCategory(character) is not (UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark)) return false;
        }
        return text.Length > 0;
    }

    private static bool ClosesBeforeOpening((string Text, bool RightToLeft)[] logicalGlyphs) {
        bool closed = false;
        foreach ((string glyph, bool rightToLeft) in logicalGlyphs) {
            if (!rightToLeft || glyph.Length != 1) continue;
            if (glyph[0] is ')' or ']' or '}') closed = true;
            else if (glyph[0] is '(' or '[' or '{') return closed;
        }
        return false;
    }

    private static byte[] ResolveVisualFragmentLevels<T>(IReadOnlyList<T> fragments, Func<T, string> getText,
        OfficeTextDirection baseDirection, bool afterArabicLetter, CancellationToken token) {
        int count = fragments.Count;
        var kinds = new VisualFragmentKind[count];
        var separators = new OfficeBidiClass[count];
        for (int index = 0; index < count; index++) {
            if ((index & 255) == 0) token.ThrowIfCancellationRequested();
            string text = getText(fragments[index]);
            kinds[index] = GetVisualFragmentKind(text);
            separators[index] = text.Length == 1 ? OfficeUnicodeTextData.GetBidiClass(text[0]) : OfficeBidiClass.ON;
            if (!afterArabicLetter && kinds[index] == VisualFragmentKind.RightToLeft) afterArabicLetter = ContainsArabicLetter(text);
        }
        JoinNumberPunctuation(kinds, separators, afterArabicLetter);
        JoinNumbersToLeftToRightText(kinds);

        bool rightToLeftBase = baseDirection == OfficeTextDirection.RightToLeft;
        bool[]? rightToLeftFollows = rightToLeftBase ? null : FindRightToLeftTextAhead(kinds);
        bool rightToLeftPrecedes = false;
        var levels = new byte[count];
        VisualFragmentKind before = VisualFragmentKind.Neutral;
        for (int start = 0; start < count;) {
            if ((start & 255) == 0) token.ThrowIfCancellationRequested();
            int end = start;
            while (end < count && kinds[end] == VisualFragmentKind.Neutral) end++;
            VisualFragmentKind after = end < count ? kinds[end] : VisualFragmentKind.Neutral;
            // Neutral fragments follow the text on both sides when it agrees, and the line otherwise.
            // Numbers count as right-to-left text here, as in the bidirectional algorithm.
            bool leftToRight = before == VisualFragmentKind.LeftToRight && after == VisualFragmentKind.LeftToRight;
            bool rightToLeft = ReadsRightToLeft(before, rightToLeftBase) && ReadsRightToLeft(after, rightToLeftBase);
            byte neutral = leftToRight ? (byte)(rightToLeftBase ? 2 : 0) : rightToLeft || rightToLeftBase ? (byte)1 : (byte)0;
            for (; start < end; start++) levels[start] = neutral;
            if (end == count) break;
            levels[end] = after switch {
                VisualFragmentKind.RightToLeft => 1,
                VisualFragmentKind.LeftToRight => (byte)(rightToLeftBase ? 2 : 0),
                _ => (byte)(rightToLeftBase || rightToLeftPrecedes && rightToLeftFollows![end] ? 2 : 0)
            };
            if (after != VisualFragmentKind.Number) rightToLeftPrecedes = after == VisualFragmentKind.RightToLeft;
            before = levels[end] == 0 ? VisualFragmentKind.LeftToRight : after;
            start = end + 1;
        }
        return levels;
    }

    private static bool ReadsRightToLeft(VisualFragmentKind kind, bool rightToLeftBase) =>
        kind == VisualFragmentKind.RightToLeft || kind == VisualFragmentKind.Number ||
        kind == VisualFragmentKind.Neutral && rightToLeftBase;

    private static VisualFragmentKind GetVisualFragmentKind(string text) {
        OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(text);
        if (direction == OfficeTextDirection.RightToLeft) return VisualFragmentKind.RightToLeft;
        if (direction == OfficeTextDirection.LeftToRight) return VisualFragmentKind.LeftToRight;
        for (int index = 0; index < text.Length; index++) {
            // The Arabic decimal and thousands separators have the class of Arabic digits.
            if (char.IsDigit(text[index]) || text[index] >= '\u0600' && OfficeUnicodeTextData.GetBidiClass(text[index]) == OfficeBidiClass.AN) return VisualFragmentKind.Number;
        }
        return VisualFragmentKind.Neutral;
    }

    internal static bool ContainsArabicLetter(string text) {
        foreach (char character in text) {
            if (character >= '\u0600' && OfficeUnicodeTextData.GetBidiClass(character) == OfficeBidiClass.AL) return true;
        }
        return false;
    }

    // A separator between two digits, and currency or percent signs beside one, belong to the number. After Arabic letters
    // the signs follow the direction of the line instead: "12%" is painted with its sign on the left.
    private static void JoinNumberPunctuation(VisualFragmentKind[] kinds, OfficeBidiClass[] classes, bool afterArabicLetter) {
        for (int index = 1; index < kinds.Length - 1; index++) {
            if (kinds[index] == VisualFragmentKind.Neutral && classes[index] is OfficeBidiClass.CS or OfficeBidiClass.ES &&
                kinds[index - 1] == VisualFragmentKind.Number && kinds[index + 1] == VisualFragmentKind.Number)
                kinds[index] = VisualFragmentKind.Number;
        }
        bool[]? readsWithLeftToRight = afterArabicLetter ? FindLeftToRightTextBefore(kinds) : null;
        for (int index = 1; index < kinds.Length; index++) {
            if (kinds[index] == VisualFragmentKind.Neutral && classes[index] == OfficeBidiClass.ET &&
                kinds[index - 1] == VisualFragmentKind.Number && JoinsSign(index - 1)) kinds[index] = VisualFragmentKind.Number;
        }
        for (int index = kinds.Length - 2; index >= 0; index--) {
            if (kinds[index] == VisualFragmentKind.Neutral && classes[index] == OfficeBidiClass.ET &&
                kinds[index + 1] == VisualFragmentKind.Number && JoinsSign(index + 1)) kinds[index] = VisualFragmentKind.Number;
        }

        bool JoinsSign(int number) => readsWithLeftToRight is null || readsWithLeftToRight[number];
    }

    // For each fragment, whether the nearest letters before it are left-to-right.
    private static bool[] FindLeftToRightTextBefore(VisualFragmentKind[] kinds) {
        var follows = new bool[kinds.Length];
        bool leftToRight = false;
        for (int index = 0; index < kinds.Length; index++) {
            follows[index] = leftToRight;
            if (kinds[index] is VisualFragmentKind.LeftToRight or VisualFragmentKind.RightToLeft) leftToRight = kinds[index] == VisualFragmentKind.LeftToRight;
        }
        return follows;
    }

    // A number next to left-to-right text, such as "Chapter 12", reads with that text.
    private static void JoinNumbersToLeftToRightText(VisualFragmentKind[] kinds) {
        VisualFragmentKind previous = VisualFragmentKind.Neutral;
        for (int index = 0; index < kinds.Length; index++) {
            if (kinds[index] == VisualFragmentKind.Neutral) continue;
            if (kinds[index] == VisualFragmentKind.Number && previous == VisualFragmentKind.LeftToRight)
                kinds[index] = VisualFragmentKind.LeftToRight;
            previous = kinds[index];
        }
        previous = VisualFragmentKind.Neutral;
        for (int index = kinds.Length - 1; index >= 0; index--) {
            if (kinds[index] == VisualFragmentKind.Neutral) continue;
            if (kinds[index] == VisualFragmentKind.Number && previous == VisualFragmentKind.LeftToRight)
                kinds[index] = VisualFragmentKind.LeftToRight;
            previous = kinds[index];
        }
    }

    // For each fragment, whether the nearest letters after it are right-to-left.
    private static bool[] FindRightToLeftTextAhead(VisualFragmentKind[] kinds) {
        var follows = new bool[kinds.Length];
        bool rightToLeft = false;
        for (int index = kinds.Length - 1; index >= 0; index--) {
            follows[index] = rightToLeft;
            if (kinds[index] is VisualFragmentKind.LeftToRight or VisualFragmentKind.RightToLeft)
                rightToLeft = kinds[index] == VisualFragmentKind.RightToLeft;
        }
        return follows;
    }

    // Levels reach two at most, so left-to-right runs inside right-to-left text turn first and then the text around them.
    private static void ReverseVisualFragmentLevels<T>(T[] fragments, byte[] levels, CancellationToken token) {
        for (byte level = 2; level >= 1; level--) {
            token.ThrowIfCancellationRequested();
            for (int start = 0; start < levels.Length;) {
                if (levels[start] < level) {
                    start++;
                    continue;
                }
                int end = start;
                while (end < levels.Length && levels[end] >= level) end++;
                Array.Reverse(fragments, start, end - start);
                start = end;
            }
        }
    }
}
