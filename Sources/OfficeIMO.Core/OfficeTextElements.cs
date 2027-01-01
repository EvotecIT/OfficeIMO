using System.Globalization;

namespace OfficeIMO.Drawing;

/// <summary>
/// Unicode text-element helpers shared by OfficeIMO.Drawing text layout and raster rendering.
/// </summary>
internal static class OfficeTextElements {
    /// <summary>Enumerates Unicode grapheme clusters without splitting surrogate pairs or combining sequences.</summary>
    public static TextElementSequence Enumerate(string? value) => new TextElementSequence(value ?? string.Empty);

    /// <summary>
    /// The grapheme clusters of one text. Words of independent code units, which are nearly all of them,
    /// are enumerated by foreach without allocating.
    /// </summary>
    internal readonly struct TextElementSequence : IEnumerable<string> {
        private readonly string _value;

        internal TextElementSequence(string value) => _value = value;

        public Enumerator GetEnumerator() => new Enumerator(_value);

        IEnumerator<string> IEnumerable<string>.GetEnumerator() => GetEnumerator();

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

        internal struct Enumerator : IEnumerator<string> {
            private readonly string _value;
            private readonly IEnumerator<string>? _segmented;
            private int _index;

            internal Enumerator(string value) {
                _value = value;
                _segmented = HasOnlyIndependentCodeUnits(value) ? null : Segment(value).GetEnumerator();
                _index = 0;
                Current = string.Empty;
            }

            public string Current { get; private set; }

            object System.Collections.IEnumerator.Current => Current;

            public bool MoveNext() {
                if (_segmented != null) {
                    if (!_segmented.MoveNext()) return false;
                    Current = _segmented.Current;
                    return true;
                }
                if (_index >= _value.Length) return false;
                Current = SingleCodeUnitElement(_value[_index++]);
                return true;
            }

            public void Dispose() => _segmented?.Dispose();

            public void Reset() => throw new NotSupportedException();
        }
    }

    private static IEnumerable<string> Segment(string value) {
        // .NET Framework splits emoji ZWJ sequences, skin-tone modifiers and flags that newer
        // runtimes keep as one grapheme, so join them here. On newer runtimes nothing is joined.
        TextElementEnumerator enumerator = StringInfo.GetTextElementEnumerator(value);
        string? pending = null;
        while (enumerator.MoveNext()) {
            string element = enumerator.GetTextElement();
            if (pending != null && ContinuesEmojiCluster(pending, element)) {
                pending += element;
                continue;
            }

            if (pending != null) yield return pending;
            pending = element;
        }

        if (pending != null) yield return pending;
    }

    private static bool ContinuesEmojiCluster(string previous, string next) {
        int first = FirstScalar(next);
        if (first == 0x200D || first >= 0x1F3FB && first <= 0x1F3FF || first >= 0xE0020 && first <= 0xE007F) return true;
        if (previous[previous.Length - 1] == '‍') return IsPictographic(first);
        return IsRegionalIndicator(first) && previous.Length == 2 && IsRegionalIndicator(FirstScalar(previous));
    }

    private static int FirstScalar(string text) =>
        text.Length > 1 && char.IsSurrogatePair(text[0], text[1]) ? char.ConvertToUtf32(text[0], text[1]) : text[0];

    private static bool IsPictographic(int scalar) => scalar >= 0x1F000 || scalar >= 0x2600 && scalar <= 0x27BF;

    /// <summary>Whether a text element begins with a character above ASCII that has Unicode's Emoji property.</summary>
    internal static bool StartsWithEmoji(string element) {
        int scalar = FirstScalar(element);
        // Above the first plane only flags and skin tones are emoji without being pictographs.
        if (scalar > 0xFFFF) return OfficeUnicodeTextData.IsExtendedPictographic(scalar) || IsRegionalIndicator(scalar) || scalar >= 0x1F3FB && scalar <= 0x1F3FF;
        for (int index = 0; index < EmojiRanges.Length; index += 2)
            if (scalar <= EmojiRanges[index + 1]) return scalar >= EmojiRanges[index];
        return false;
    }

    // The first and last characters of each range with the Emoji property in the first plane, from U+0080 on (Unicode 17.0, emoji-data.txt).
    private const string EmojiRanges =
        "\u00A9\u00A9\u00AE\u00AE\u203C\u203C\u2049\u2049\u2122\u2122\u2139\u2139\u2194\u2199\u21A9\u21AA\u231A\u231B\u2328\u2328" +
        "\u23CF\u23CF\u23E9\u23F3\u23F8\u23FA\u24C2\u24C2\u25AA\u25AB\u25B6\u25B6\u25C0\u25C0\u25FB\u25FE\u2600\u2604\u260E\u260E" +
        "\u2611\u2611\u2614\u2615\u2618\u2618\u261D\u261D\u2620\u2620\u2622\u2623\u2626\u2626\u262A\u262A\u262E\u262F\u2638\u263A" +
        "\u2640\u2640\u2642\u2642\u2648\u2653\u265F\u2660\u2663\u2663\u2665\u2666\u2668\u2668\u267B\u267B\u267E\u267F\u2692\u2697" +
        "\u2699\u2699\u269B\u269C\u26A0\u26A1\u26A7\u26A7\u26AA\u26AB\u26B0\u26B1\u26BD\u26BE\u26C4\u26C5\u26C8\u26C8\u26CE\u26CF" +
        "\u26D1\u26D1\u26D3\u26D4\u26E9\u26EA\u26F0\u26F5\u26F7\u26FA\u26FD\u26FD\u2702\u2702\u2705\u2705\u2708\u270D\u270F\u270F" +
        "\u2712\u2712\u2714\u2714\u2716\u2716\u271D\u271D\u2721\u2721\u2728\u2728\u2733\u2734\u2744\u2744\u2747\u2747\u274C\u274C" +
        "\u274E\u274E\u2753\u2755\u2757\u2757\u2763\u2764\u2795\u2797\u27A1\u27A1\u27B0\u27B0\u27BF\u27BF\u2934\u2935\u2B05\u2B07" +
        "\u2B1B\u2B1C\u2B50\u2B50\u2B55\u2B55\u3030\u3030\u303D\u303D\u3297\u3297\u3299\u3299";

    private static bool IsRegionalIndicator(int scalar) => scalar >= 0x1F1E6 && scalar <= 0x1F1FF;

    // Nothing below the combining marks joins its neighbour except CR LF.
    private const char FirstCombiningMark = '\u0300';
    // Independent code units end with the Cyrillic Supplement block.
    private const char LastIndependentCodeUnit = '\u052F';
    private static readonly string?[] SingleCodeUnitElements = new string?[LastIndependentCodeUnit + 1];

    /// <summary>Recognizes the shared subset that needs no Unicode grapheme segmentation.</summary>
    internal static bool HasOnlySingleCodeUnitElements(string value, System.Threading.CancellationToken cancellationToken = default) {
        for (int index = 0; index < value.Length; index++) {
            if ((index & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            char current = value[index];
            if (current >= FirstCombiningMark || current == '\r') return false;
        }
        return true;
    }

    private static string SingleCodeUnitElement(char value) =>
        value <= LastIndependentCodeUnit ? SingleCodeUnitElements[value] ??= value.ToString() : value.ToString();

    /// <summary>
    /// Recognizes text in which every code unit is its own grapheme cluster: the single-code-unit subset
    /// plus Greek and Cyrillic letters. Those blocks hold no combining, prepended or joining characters
    /// apart from the Cyrillic combining marks U+0483-U+0489, so no rule can join their neighbours.
    /// </summary>
    internal static bool HasOnlyIndependentCodeUnits(string value) {
        for (int index = 0; index < value.Length; index++) {
            if (!IsIndependentCodeUnit(value[index])) return false;
        }
        return true;
    }

    /// <summary>
    /// Returns the text element starting at <paramref name="index"/>, as <see cref="StringInfo.GetNextTextElement(string, int)"/>
    /// does, without segmenting when that code unit and the next one are independent.
    /// </summary>
    internal static string NextTextElement(string text, int index) {
        if ((uint)index < (uint)text.Length && IsIndependentCodeUnit(text[index])
            && (index + 1 == text.Length || IsIndependentCodeUnit(text[index + 1]))) {
            return SingleCodeUnitElement(text[index]);
        }
        return StringInfo.GetNextTextElement(text, index);
    }

    private static bool IsIndependentCodeUnit(char value) => value < FirstCombiningMark
        ? value != '\r'
        : value >= 'Ͱ' && value <= LastIndependentCodeUnit && (value < '҃' || value > '҉');

    /// <summary>Counts Unicode grapheme clusters as <see cref="Enumerate"/> yields them, without materializing them for single-code-unit text.</summary>
    internal static int Count(string? value) {
        if (string.IsNullOrEmpty(value)) return 0;
        if (HasOnlyIndependentCodeUnits(value!)) return value!.Length;
        int count = 0;
        foreach (string _ in Enumerate(value)) count++;
        return count;
    }

    /// <summary>Splits text into Unicode grapheme clusters.</summary>
    public static IReadOnlyList<string> Split(string? value, bool includeEmptyElement = false) {
        var elements = new List<string>(value?.Length ?? 0);
        foreach (string element in Enumerate(value)) {
            elements.Add(element);
        }

        return elements.Count == 0 && includeEmptyElement
            ? new[] { string.Empty }
            : elements;
    }

    /// <summary>Removes the last Unicode grapheme cluster.</summary>
    public static string RemoveLast(string value) {
        int[] indexes = StringInfo.ParseCombiningCharacters(value);
        return indexes.Length <= 1 ? string.Empty : value.Substring(0, indexes[indexes.Length - 1]);
    }

    /// <summary>Removes the first Unicode grapheme cluster.</summary>
    public static string RemoveFirst(string value) {
        int[] indexes = StringInfo.ParseCombiningCharacters(value);
        return indexes.Length <= 1 ? string.Empty : value.Substring(indexes[1]);
    }

    /// <summary>Determines whether text contains a scalar from a right-to-left script range.</summary>
    public static bool ContainsRightToLeft(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = 0; index < value!.Length; index++) {
            int scalar = value[index];
            if (char.IsHighSurrogate(value[index]) && index + 1 < value.Length && char.IsLowSurrogate(value[index + 1])) {
                scalar = char.ConvertToUtf32(value[index], value[++index]);
            }

            if (IsRightToLeftScalar(scalar)) return true;
        }

        return false;
    }

    /// <summary>Determines whether text contains a script that requires joining or contextual shaping.</summary>
    public static bool ContainsJoiningScript(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = 0; index < value!.Length; index++) {
            int scalar = value[index];
            if (char.IsHighSurrogate(value[index]) && index + 1 < value.Length && char.IsLowSurrogate(value[index + 1])) {
                scalar = char.ConvertToUtf32(value[index], value[++index]);
            }
            if (IsJoiningScriptScalar(scalar)) return true;
        }
        return false;
    }

    /// <summary>
    /// Determines whether text contains an Indic, Southeast Asian, or related script whose glyph
    /// selection or mark positioning requires a full shaping engine.
    /// </summary>
    public static bool ContainsShapingRequiredScript(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = 0; index < value!.Length; index++) {
            int scalar = value[index];
            if (char.IsHighSurrogate(value[index]) && index + 1 < value.Length && char.IsLowSurrogate(value[index + 1])) {
                scalar = char.ConvertToUtf32(value[index], value[++index]);
            }
            if (IsShapingRequiredScriptScalar(scalar)) return true;
        }
        return false;
    }

    /// <summary>Determines whether text contains explicit Unicode bidi embedding, override, or isolate controls.</summary>
    public static bool ContainsBidiControl(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        foreach (char character in value!) {
            if (character == '\u061C' || character == '\u200E' || character == '\u200F'
                || character >= '\u202A' && character <= '\u202E'
                || character >= '\u2066' && character <= '\u2069') return true;
        }
        return false;
    }

    /// <summary>Determines whether a grapheme remains upright in mixed-orientation vertical text.</summary>
    public static bool IsVerticalMixedOrientationUpright(string? textElement) {
        if (string.IsNullOrEmpty(textElement) || char.IsWhiteSpace(textElement!, 0)) return true;
        int codePoint = char.ConvertToUtf32(textElement!, 0);
        return (codePoint >= 0x1100 && codePoint <= 0x11FF)
            || (codePoint >= 0x2E80 && codePoint <= 0xA4CF)
            || (codePoint >= 0xAC00 && codePoint <= 0xD7AF)
            || (codePoint >= 0xF900 && codePoint <= 0xFAFF)
            || (codePoint >= 0xFE10 && codePoint <= 0xFE1F)
            || (codePoint >= 0xFE30 && codePoint <= 0xFE6F)
            || (codePoint >= 0xFF01 && codePoint <= 0xFF60)
            || (codePoint >= 0xFFE0 && codePoint <= 0xFFE6)
            || codePoint >= 0x1F000;
    }

    /// <summary>Determines whether text contains a Unicode variation selector.</summary>
    public static bool ContainsVariationSelector(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = 0; index < value!.Length;) {
            int scalar = ReadScalar(value, ref index);
            if (IsVariationSelector(scalar)) return true;
        }
        return false;
    }

    /// <summary>Removes the variation selectors, for a font that has the characters but does not list their sequence.</summary>
    internal static string RemoveVariationSelectors(string value) {
        if (!ContainsVariationSelector(value)) return value;
        var result = new System.Text.StringBuilder(value.Length);
        for (int index = 0; index < value.Length;) {
            int start = index;
            if (!IsVariationSelector(ReadScalar(value, ref index))) result.Append(value, start, index - start);
        }
        return result.ToString();
    }

    /// <summary>Determines whether a scalar is a Unicode variation selector (VS1 to VS256).</summary>
    internal static bool IsVariationSelector(int scalar) =>
        scalar >= 0xFE00 && scalar <= 0xFE0F || scalar >= 0xE0100 && scalar <= 0xE01EF;

    /// <summary>
    /// Detects UTS #51 sequence components that fonts combine through GSUB without any
    /// control character: emoji modifiers (skin tones) and regional indicators (flags).
    /// </summary>
    internal static bool ContainsEmojiModifierOrRegionalIndicator(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = 0; index < value!.Length;) {
            int scalar = ReadScalar(value, ref index);
            if (scalar >= 0x1F3FB && scalar <= 0x1F3FF || scalar >= 0x1F1E6 && scalar <= 0x1F1FF) return true;
        }
        return false;
    }

    /// <summary>
    /// Detects the joiners ZWJ and ZWNJ and every other UTS #51 sequence component: variation
    /// selectors, the combining enclosing keycap, emoji modifiers, regional indicators and tags.
    /// Only the font's own substitutions can render these; scalar glyph output cannot.
    /// </summary>
    internal static bool ContainsJoinerOrEmojiSequence(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = FirstAtOrAbove(value!, '\u200C'); index < value!.Length;) {
            if (value[index] < 0x200C) { index++; continue; }
            int scalar = ReadScalar(value, ref index);
            if (scalar is 0x200C or 0x200D or 0x20E3 || IsVariationSelector(scalar)
                || scalar >= 0x1F3FB && scalar <= 0x1F3FF || scalar >= 0x1F1E6 && scalar <= 0x1F1FF
                || scalar >= 0xE0020 && scalar <= 0xE007F) return true;
        }
        return false;
    }

    // Most text has no character that high, so one vectorized search settles the whole value.
    private static int FirstAtOrAbove(string value, char minimum) {
#if NET8_0_OR_GREATER
        int index = value.AsSpan().IndexOfAnyInRange(minimum, char.MaxValue);
        return index < 0 ? value.Length : index;
#else
        int index = 0;
        while (index < value.Length && value[index] < minimum) index++;
        return index;
#endif
    }

    /// <summary>Determines whether text contains a combining mark or Unicode joining control.</summary>
    public static bool ContainsCombiningMarkOrJoiner(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = 0; index < value!.Length;) {
            int scalarIndex = index;
            int scalar = ReadScalar(value, ref index);
            if (scalar == 0x200C || scalar == 0x200D) return true;
            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(value, scalarIndex);
            if (IsCombiningMarkCategory(category)) return true;
        }
        return false;
    }

    /// <summary>Detects marks requiring attachment independently of Arabic joining and bidi ordering.</summary>
    internal static bool ContainsCombiningMark(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = FirstAtOrAbove(value!, FirstCombiningMark); index < value!.Length;) {
            // No character below the combining marks is one; skip the category lookup.
            if (value[index] < FirstCombiningMark) {
                index++;
                continue;
            }
            int scalarIndex = index;
            ReadScalar(value, ref index);
            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(value, scalarIndex);
            if (IsCombiningMarkCategory(category)) return true;
        }
        return false;
    }

    /// <summary>Determines whether a Unicode scalar is a nonspacing, spacing, or enclosing mark.</summary>
    internal static bool IsCombiningMark(int scalar) => IsCombiningMarkCategory(
        scalar <= char.MaxValue
            ? char.GetUnicodeCategory((char)scalar)
            : CharUnicodeInfo.GetUnicodeCategory(char.ConvertFromUtf32(scalar), 0));

    private static bool IsCombiningMarkCategory(UnicodeCategory category) =>
        category == UnicodeCategory.NonSpacingMark ||
        category == UnicodeCategory.SpacingCombiningMark ||
        category == UnicodeCategory.EnclosingMark;

    internal static bool ContainsZeroWidthJoinerSequence(string? value) {
        if (string.IsNullOrEmpty(value)) return false;
        for (int index = 0; index < value!.Length;) {
            int scalar = ReadScalar(value, ref index);
            if (scalar == 0x200D && index < value.Length) return true;
        }
        return false;
    }

    /// <summary>
    /// Determines whether a scalar is a shaping or directional control that does not require a
    /// standalone glyph during font fallback coverage checks.
    /// </summary>
    public static bool IsIgnorableFontCoverageScalar(int scalar) =>
        scalar == 0x061C || scalar == 0x200C || scalar == 0x200D || scalar == 0x2060
        || scalar >= 0x200E && scalar <= 0x200F
        || scalar >= 0x202A && scalar <= 0x202E
        || scalar >= 0x2066 && scalar <= 0x2069
        || scalar >= 0xFE00 && scalar <= 0xFE0F
        || scalar >= 0xE0100 && scalar <= 0xE01EF;

    /// <summary>Keeps the existing font-coverage exemption for tab and line controls.
    /// Spacing separators still require their own mapped glyph.</summary>
    internal static bool IsFontCoverageWhitespaceControl(int scalar) =>
        scalar >= 0x0009 && scalar <= 0x000D || scalar == 0x0085
        || scalar == 0x2028 || scalar == 0x2029;

    /// <summary>Resolves base direction from the first strong Unicode character.</summary>
    public static OfficeTextDirection ResolveBaseDirection(string? value) {
        if (string.IsNullOrEmpty(value)) {
            return OfficeTextDirection.Auto;
        }

        for (int index = 0; index < value!.Length;) {
            int scalarIndex = index;
            int scalar = ReadScalar(value, ref index);
            if (scalar == 0x061C || scalar == 0x200F) {
                return OfficeTextDirection.RightToLeft;
            }

            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(value, scalarIndex);
            if (IsRightToLeftScalar(scalar) &&
                (IsLetterCategory(category) || category == UnicodeCategory.OtherNotAssigned)) {
                return OfficeTextDirection.RightToLeft;
            }

            if (scalar == 0x200E) {
                return OfficeTextDirection.LeftToRight;
            }

            if (IsStrongLeftToRightCategory(category)) {
                return OfficeTextDirection.LeftToRight;
            }
        }

        return OfficeTextDirection.Auto;
    }

    /// <summary>Determines whether a Unicode scalar belongs to a right-to-left script range.</summary>
    // Latin, Greek and Cyrillic text fails every range below; test the lowest bound first.
    public static bool IsRightToLeftScalar(int scalar) =>
        scalar >= 0x0590 && (
        IsInRange(scalar, 0x0590, 0x05FF) ||
        IsInRange(scalar, 0x0600, 0x06FF) ||
        IsInRange(scalar, 0x0700, 0x074F) ||
        IsInRange(scalar, 0x0750, 0x077F) ||
        IsInRange(scalar, 0x0780, 0x07BF) ||
        IsInRange(scalar, 0x07C0, 0x07FF) ||
        IsInRange(scalar, 0x0800, 0x083F) ||
        IsInRange(scalar, 0x0840, 0x085F) ||
        IsInRange(scalar, 0x0860, 0x089F) ||
        IsInRange(scalar, 0x08A0, 0x08FF) ||
        IsInRange(scalar, 0xFB1D, 0xFDFF) ||
        IsInRange(scalar, 0xFE70, 0xFEFF) ||
        IsInRange(scalar, 0x10800, 0x10FFF) ||
        IsInRange(scalar, 0x1E800, 0x1E8DF) ||
        IsInRange(scalar, 0x1E900, 0x1E95F) ||
        IsInRange(scalar, 0x1EE00, 0x1EEFF));

    /// <summary>
    /// Whether the character is written with several scripts although its block is Arabic: comma, semicolon,
    /// question mark and tatweel (Unicode script Common). It takes the script of the text before it.
    /// </summary>
    internal static bool IsSharedArabicPunctuation(int scalar) => scalar is 0x060C or 0x061B or 0x061F or 0x0640;

    /// <summary>Thaana, whose letters do not join. Its vowel signs are marks above and below the letters.</summary>
    internal static bool IsThaana(int scalar) => IsInRange(scalar, 0x0780, 0x07BF);

    internal static bool IsJoiningScriptScalar(int scalar) =>
        IsInRange(scalar, 0x0600, 0x08FF) && !IsThaana(scalar)
        || IsInRange(scalar, 0xFB50, 0xFDFF)
        || IsInRange(scalar, 0xFE70, 0xFEFF)
        || IsInRange(scalar, 0x1EE00, 0x1EEFF);

    internal static bool IsShapingRequiredScriptScalar(int scalar) =>
        scalar >= 0x0900 && !OfficeIndicProfiles.IsSharedIndic(scalar) && (
        IsInRange(scalar, 0x0900, 0x0DFF) // Indic scripts
        || IsInRange(scalar, 0x0E00, 0x0FFF) // Thai, Lao, Tibetan
        || IsInRange(scalar, 0x1000, 0x109F) // Myanmar
        || IsInRange(scalar, 0x1780, 0x17FF) || IsInRange(scalar, 0x19E0, 0x19FF) // Khmer
        || IsInRange(scalar, 0x116D0, 0x116E3) // Myanmar digits
        || IsInRange(scalar, 0x1800, 0x18AF) // Mongolian
        || IsInRange(scalar, 0x1900, 0x197F) // Limbu and Tai Le
        || IsInRange(scalar, 0x1980, 0x19DF) // New Tai Lue
        || IsInRange(scalar, 0x1A00, 0x1A1F) // Buginese
        || IsInRange(scalar, 0x1A20, 0x1AAF) // Tai Tham
        || IsInRange(scalar, 0x1B00, 0x1C4F) // Balinese through Lepcha
        || IsInRange(scalar, 0xA800, 0xA87F) // Syloti Nagri and Phags-pa
        || IsInRange(scalar, 0xA880, 0xA8FF) // Saurashtra and Devanagari Extended
        || IsInRange(scalar, 0xA900, 0xA95F) // Kayah Li and Rejang
        || IsInRange(scalar, 0xA980, 0xAA7F) // Javanese, Myanmar extensions, Cham
        || IsInRange(scalar, 0xAA80, 0xAADF) // Tai Viet
        || IsInRange(scalar, 0xABC0, 0xABFF) // Meetei Mayek
        || IsInRange(scalar, 0x11000, 0x11FFF) // Supplementary Brahmic scripts
        || OfficeUnicodeTextData.GetIndicScriptMask(scalar) != 0);

    private static bool IsStrongLeftToRightCategory(UnicodeCategory category) =>
        IsLetterCategory(category);

    private static bool IsLetterCategory(UnicodeCategory category) =>
        category == UnicodeCategory.UppercaseLetter ||
        category == UnicodeCategory.LowercaseLetter ||
        category == UnicodeCategory.TitlecaseLetter ||
        category == UnicodeCategory.ModifierLetter ||
        category == UnicodeCategory.OtherLetter;

    private static int ReadScalar(string text, ref int index) {
        char first = text[index++];
        return char.IsHighSurrogate(first) &&
            index < text.Length &&
            char.IsLowSurrogate(text[index])
            ? char.ConvertToUtf32(first, text[index++])
            : first;
    }

    private static bool IsInRange(int value, int minimum, int maximum) => value >= minimum && value <= maximum;
}
