using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>The characters a font subset has to draw, including those that a text shaper uses in their place.</summary>
internal sealed class OfficeFontSubsetText {
    private readonly HashSet<int> _scalars = new HashSet<int> {
        // Spaces, hyphens, joiners, the ellipsis and the dotted circle can stand in for other characters.
        ' ', '-', 0x00A0, 0x00AD, 0x2010, 0x2011, 0x200C, 0x200D, 0x2026, 0x25CC,
        // Browsers measure these where the font does not state its x-height, cap height or digit width.
        'x', 'H', '0'
    };
    private readonly HashSet<(int Scalar, int Selector)> _sequences = new HashSet<(int, int)>();

    /// <summary>Whether the text turns on font features that are off by default, so any substitution can apply.</summary>
    internal bool UsesOptionalFeatures { get; set; }

    /// <summary>Characters followed by a variation selector.</summary>
    internal IEnumerable<(int Scalar, int Selector)> VariationSequences => _sequences;

    /// <summary>Capitals that a browser draws, at a smaller size, as the small capitals a font does not have.</summary>
    internal static string GetCapitals(string text) {
        // The compatibility decomposition splits letters whose capital is several letters, such as the ligature fi.
        string valid = ReplaceLoneSurrogates(text);
        return (valid + Normalize(valid, NormalizationForm.FormKD)).ToUpperInvariant().Replace("\u00DF", "SS").Replace('\u0131', 'I');
    }

    internal void Add(string text) {
        if (!AddScalars(text, collectSequences: true)) return;
        // Shapers compose and decompose accents to match the glyphs a font has.
        string valid = ReplaceLoneSurrogates(text);
        string? decomposed = Normalize(valid, NormalizationForm.FormD);
        if (decomposed == null) return;
        AddScalars(decomposed);
        AddScalars(Normalize(valid, NormalizationForm.FormC)!);
        // A font can have the letter with only some of its accents, and a shaper combines those it has in their order.
        var letters = new List<string>();
        for (int index = 0; index < decomposed.Length;) {
            string scalar = char.ConvertFromUtf32(ReadScalar(decomposed, ref index));
            if (!IsMark(scalar)) {
                letters.Clear();
                letters.Add(scalar);
                continue;
            }
            // Few characters are composed from one letter, so the list stays short.
            for (int known = 0, count = letters.Count; known < count; known++) {
                string composed = Normalize(letters[known] + scalar, NormalizationForm.FormC)!;
                if (composed.Length != (char.IsHighSurrogate(composed[0]) ? 2 : 1) || letters.Contains(composed)) continue;
                letters.Add(composed);
                AddScalars(composed);
            }
        }
    }

    /// <summary>All characters to keep, for a font that maps the characters <paramref name="isMapped"/> accepts.</summary>
    internal HashSet<int> Expand(Func<int, bool> isMapped) {
        var scalars = new HashSet<int>(_scalars);
        // A figure space is as wide as a digit and a punctuation space as a period.
        if (scalars.Contains(0x2008)) scalars.UnionWith(new int[] { '.', ',' });
        bool complex = false, thai = false;
        foreach (int scalar in _scalars) {
            complex |= scalar >= 0x0590;
            thai |= scalar is >= 0x0E00 and <= 0x0E7F;
            // Right-to-left text shows brackets mirrored.
            if (scalar <= char.MaxValue) scalars.Add(OfficeBidiMirroring.Mirror((char)scalar));
        }
        if (!complex) return scalars;
        // Vowel signs that a shaper splits into two glyphs.
        if (scalars.Contains(0x0E33)) scalars.UnionWith(new[] { 0x0E4D, 0x0E32 });
        if (scalars.Contains(0x0EB3)) scalars.UnionWith(new[] { 0x0ECD, 0x0EB2 });
        if (scalars.Overlaps(new[] { 0x17BE, 0x17BF, 0x17C0, 0x17C4, 0x17C5 })) scalars.Add(0x17C1);
        // Older Thai fonts keep shifted marks in the private use area.
        if (thai) {
            scalars.UnionWith(Enumerable.Range(0xF700, 0x1B));
            scalars.UnionWith(Enumerable.Range(0xF884, 0x16));
        }
        // Presentation forms: Hebrew and Arabic for fonts without substitutions, and vertical punctuation.
        HashSet<int>? available = null;
        foreach ((int start, int end) in new[] { (0xFB1D, 0xFDFF), (0xFE10, 0xFE4F), (0xFE70, 0xFEFC) }) {
            for (int form = start; form <= end; form++) {
                if (scalars.Contains(form) || !isMapped(form)) continue;
                available ??= new HashSet<int>(scalars.SelectMany(static scalar => scalar is >= 0xD800 and <= 0xDFFF
                    ? new[] { scalar } : CompatibilityScalars(scalar).Concat(new[] { scalar })));
                if (CompatibilityScalars(form).All(available.Contains)) scalars.Add(form);
            }
        }
        return scalars;
    }

    // Returns whether the text has characters beyond ASCII.
    private bool AddScalars(string text, bool collectSequences = false) {
        bool extended = false;
        int previous = -1;
        for (int index = 0; index < text.Length;) {
            int scalar = ReadScalar(text, ref index);
            extended |= scalar > 0x7F;
            _scalars.Add(scalar);
            if (collectSequences && previous >= 0 && scalar is >= 0xFE00 and <= 0xFE0F or >= 0xE0100 and <= 0xE01EF) _sequences.Add((previous, scalar));
            previous = scalar;
        }
        return extended;
    }

    private static int ReadScalar(string text, ref int index) {
        char first = text[index++];
        return char.IsHighSurrogate(first) && index < text.Length && char.IsLowSurrogate(text[index])
            ? char.ConvertToUtf32(first, text[index++]) : first;
    }

    private static string ReplaceLoneSurrogates(string text) {
        var result = new StringBuilder(text.Length);
        for (int index = 0; index < text.Length;) {
            int scalar = ReadScalar(text, ref index);
            result.Append(scalar is >= 0xD800 and <= 0xDFFF ? "\uFFFD" : char.ConvertFromUtf32(scalar));
        }
        return result.ToString();
    }

    private static IEnumerable<int> CompatibilityScalars(int scalar) {
        string text = char.ConvertFromUtf32(scalar);
        return OfficeUnicodeBidi.ToScalars(Normalize(text, NormalizationForm.FormKD) ?? text, out _);
    }

    private static bool IsMark(string scalar) => System.Globalization.CharUnicodeInfo.GetUnicodeCategory(scalar, 0) is
        System.Globalization.UnicodeCategory.NonSpacingMark or System.Globalization.UnicodeCategory.SpacingCombiningMark;

    // Returns null where the platform has no normalization data, or for a code point it does not accept.
    private static string? Normalize(string text, NormalizationForm form) {
        try {
            return text.Normalize(form);
        } catch (Exception exception) when (exception is PlatformNotSupportedException or ArgumentException) {
            return null;
        }
    }
}
