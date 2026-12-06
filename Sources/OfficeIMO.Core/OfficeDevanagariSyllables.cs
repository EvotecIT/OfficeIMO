namespace OfficeIMO.Drawing;

using Category = OfficeIndicSyllabicCategory;
using Glyph = OfficeOpenTypeSubstitution.GlyphToken;
using Position = OfficeIndicPositionalCategory;

/// <summary>Finds the shaping units used by the Devanagari OpenType script.</summary>
internal static class OfficeDevanagariSyllables {
    internal readonly record struct Syllable(int Start, int End, bool MissingBase);

    internal static Syllable Read(IReadOnlyList<Glyph> glyphs, int start) {
        int next = start;
        Category first = GetCategory(glyphs, next);
        bool missingBase = IsMark(first);
        if (IsConsonant(first)) {
            next++;
            SkipNukta(glyphs, ref next);
            while (GetCategory(glyphs, next) == Category.Virama) {
                next++;
                if (IsJoinControl(GetCategory(glyphs, next)))
                    return new Syllable(start, next + 1, false);
                if (!IsConsonant(GetCategory(glyphs, next)))
                    return new Syllable(start, ReadSigns(glyphs, next), false);
                next++;
                SkipNukta(glyphs, ref next);
            }
        } else if (first is Category.VowelIndependent or Category.ConsonantPlaceholder) {
            next++;
            SkipNukta(glyphs, ref next);
            if (IsJoinControl(GetCategory(glyphs, next))) {
                int consonant = GetCategory(glyphs, next + 1) == Category.Virama ? next + 2 : next + 1;
                if (IsConsonant(GetCategory(glyphs, consonant))) {
                    next = consonant + 1;
                    SkipNukta(glyphs, ref next);
                }
            }
        } else if (!missingBase) {
            return new Syllable(start, start + 1, false);
        }

        int positions = 0;
        while (GetCategory(glyphs, next) == Category.VowelDependent) {
            int position = 1 << (int)OfficeUnicodeTextData.GetDevanagariPositionalCategory(glyphs[next].Scalar);
            if ((positions & position) != 0) break;
            positions |= position;
            next++;
        }
        if (missingBase || positions != 0) SkipNukta(glyphs, ref next);
        if (GetCategory(glyphs, next) == Category.Virama) {
            next++;
            if (IsJoinControl(GetCategory(glyphs, next))) next++;
        }
        return new Syllable(start, Math.Max(start + 1, ReadSigns(glyphs, next)), missingBase);
    }

    internal static bool IsConsonant(Category category) =>
        category is Category.Consonant or Category.ConsonantDead or Category.ConsonantWithStacker;

    internal static bool IsJoinControl(Category category) => category is Category.Joiner or Category.NonJoiner;

    internal static bool IsPreBaseMatra(int scalar) =>
        OfficeUnicodeTextData.GetDevanagariSyllabicCategory(scalar) == Category.VowelDependent &&
        OfficeUnicodeTextData.GetDevanagariPositionalCategory(scalar) == Position.Left;

    internal static bool IsMark(Category category) =>
        category is Category.Bindu or Category.Visarga or Category.Nukta or Category.Virama or Category.VowelDependent or Category.CantillationMark;

    private static Category GetCategory(IReadOnlyList<Glyph> glyphs, int index) => index < glyphs.Count
        ? OfficeUnicodeTextData.GetDevanagariSyllabicCategory(glyphs[index].Scalar) : Category.Other;

    private static void SkipNukta(IReadOnlyList<Glyph> glyphs, ref int index) {
        if (GetCategory(glyphs, index) == Category.Nukta) index++;
    }

    private static int ReadSigns(IReadOnlyList<Glyph> glyphs, int index) {
        if (GetCategory(glyphs, index) is Category.Bindu or Category.Visarga) index++;
        while (GetCategory(glyphs, index) == Category.CantillationMark) index++;
        return index;
    }
}
