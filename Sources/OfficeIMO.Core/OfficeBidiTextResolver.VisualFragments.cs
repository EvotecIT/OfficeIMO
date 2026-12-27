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
        byte[] levels = ResolveVisualFragmentLevels(visualFragments, getText, baseDirection, token);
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
        CancellationToken token = default) {
        byte[] levels = ResolveVisualFragmentLevels(visualGlyphs, static glyph => glyph, baseDirection, token);
        var glyphs = new (string Text, bool RightToLeft)[levels.Length];
        for (int index = 0; index < glyphs.Length; index++) glyphs[index] = (visualGlyphs[index], (levels[index] & 1) == 1);
        ReverseVisualFragmentLevels(glyphs, levels, token);
        bool mirror = ClosesBeforeOpening(glyphs);
        var text = new StringBuilder();
        foreach ((string glyph, bool rightToLeft) in glyphs) text.Append(mirror && rightToLeft ? MirrorText(glyph) : glyph);
        return text.ToString();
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
        OfficeTextDirection baseDirection, CancellationToken token) {
        int count = fragments.Count;
        var kinds = new VisualFragmentKind[count];
        var separators = new OfficeBidiClass[count];
        for (int index = 0; index < count; index++) {
            if ((index & 255) == 0) token.ThrowIfCancellationRequested();
            string text = getText(fragments[index]);
            kinds[index] = GetVisualFragmentKind(text);
            separators[index] = text.Length == 1 ? OfficeUnicodeTextData.GetBidiClass(text[0]) : OfficeBidiClass.ON;
        }
        JoinNumberPunctuation(kinds, separators);
        JoinNumbersToLeftToRightText(kinds);

        bool rightToLeftBase = baseDirection == OfficeTextDirection.RightToLeft;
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
                _ => (byte)(rightToLeftBase || IsBetweenRightToLeftText(kinds, end) ? 2 : 0)
            };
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
            if (char.IsDigit(text[index])) return VisualFragmentKind.Number;
        }
        return VisualFragmentKind.Neutral;
    }

    // A separator between two digits, and currency or percent signs beside one, belong to the number.
    private static void JoinNumberPunctuation(VisualFragmentKind[] kinds, OfficeBidiClass[] classes) {
        for (int index = 1; index < kinds.Length - 1; index++) {
            if (kinds[index] == VisualFragmentKind.Neutral && classes[index] is OfficeBidiClass.CS or OfficeBidiClass.ES &&
                kinds[index - 1] == VisualFragmentKind.Number && kinds[index + 1] == VisualFragmentKind.Number)
                kinds[index] = VisualFragmentKind.Number;
        }
        for (int index = 1; index < kinds.Length; index++) {
            if (kinds[index] == VisualFragmentKind.Neutral && classes[index] == OfficeBidiClass.ET &&
                kinds[index - 1] == VisualFragmentKind.Number) kinds[index] = VisualFragmentKind.Number;
        }
        for (int index = kinds.Length - 2; index >= 0; index--) {
            if (kinds[index] == VisualFragmentKind.Neutral && classes[index] == OfficeBidiClass.ET &&
                kinds[index + 1] == VisualFragmentKind.Number) kinds[index] = VisualFragmentKind.Number;
        }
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

    private static bool IsBetweenRightToLeftText(VisualFragmentKind[] kinds, int index) {
        int left = index - 1, right = index + 1;
        while (left >= 0 && kinds[left] is VisualFragmentKind.Neutral or VisualFragmentKind.Number) left--;
        while (right < kinds.Length && kinds[right] is VisualFragmentKind.Neutral or VisualFragmentKind.Number) right++;
        return left >= 0 && right < kinds.Length && kinds[left] == VisualFragmentKind.RightToLeft &&
            kinds[right] == VisualFragmentKind.RightToLeft;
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
