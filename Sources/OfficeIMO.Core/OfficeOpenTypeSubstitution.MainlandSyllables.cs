using Category = OfficeIMO.Drawing.OfficeIndicSyllabicCategory;
using Position = OfficeIMO.Drawing.OfficeIndicPositionalCategory;

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubstitution {
    private const int MaximumMainlandSyllable = 64;
    private const int KhmerCoeng = 0x17D2;
    private const int KhmerRo = 0x179A;
    private const int MyanmarVirama = 0x1039;
    private const int MyanmarAsat = 0x103A;
    private const int MyanmarMedialRa = 0x103C;

    internal bool TryApplyMainlandSyllableDefaults(List<GlyphToken> glyphs, string script, ScriptShapingContext context) {
        // A non-joiner can change ownership inside the mapped grapheme. Decline
        // before any reordering while the profile has no source boundary there.
        foreach (GlyphToken glyph in glyphs) {
            context.Charge();
            if (glyph.Scalar == 0x200C) return false;
        }
        List<ArabicFeatureLookup>? lookups = context.Lookups(script);
        if (lookups == null) return false;
        int originalCount = glyphs.Count;
        var shaped = new List<GlyphToken>(originalCount);
        bool khmer = script == "khmr";
        // A stacked or medial form belongs to one syllable. Across a boundary the virama of a kinzi would
        // subjoin the next syllable's consonant. Khmer presentation forms still see the full script run.
        List<ArabicFeatureLookup> syllableLookups = lookups.FindAll(lookup => IsSyllableStage(lookup.Stage, khmer));
        for (int start = 0; start < originalCount;) {
            context.Charge();
            int scalar = glyphs[start].Scalar;
            int kinziCount = !khmer && IsKinzi(glyphs, start) ? 3 : 0;
            int baseIndex = start + kinziCount;
            bool hasBase = baseIndex < originalCount && IsMainlandBase(glyphs[baseIndex].Scalar, script);
            if (!hasBase && kinziCount == 0 && !IsSyllableMark(scalar, script)) {
                shaped.Add(glyphs[start++]);
                continue;
            }

            int end = FindMainlandSyllableEnd(glyphs, start, baseIndex, hasBase, khmer, context);
            if (end - start > MaximumMainlandSyllable) return false;
            var syllable = new List<GlyphToken>();
            if (!TryReorderMainlandSyllable(glyphs, start, end, baseIndex, hasBase, khmer, syllable, context)) return false;
            foreach (ArabicFeatureLookup lookup in syllableLookups) {
                context.Charge();
                ApplyIndependentlyFilteredLookup(syllable, lookup, context);
            }
            shaped.AddRange(syllable);
            start = end;
        }

        foreach (ArabicFeatureLookup lookup in lookups) {
            context.Charge();
            if (!IsSyllableStage(lookup.Stage, khmer)) ApplyIndependentlyFilteredLookup(shaped, lookup, context);
        }
        glyphs.Clear();
        glyphs.AddRange(shaped);
        return true;
    }

    private static bool IsSyllableStage(string stage, bool khmer) => khmer
        ? stage is "ccmp" or "locl" or "pref" or "blwf" or "abvf" or "pstf"
        : stage is not ("clig" or "liga");

    private static int FindMainlandSyllableEnd(List<GlyphToken> glyphs, int start, int baseIndex, bool hasBase,
        bool khmer, ScriptShapingContext context) {
        int end = hasBase ? baseIndex + 1 : baseIndex;
        int stacker = khmer ? KhmerCoeng : MyanmarVirama;
        string script = khmer ? "khmr" : "mym2";
        int stacks = 0;
        while (end < glyphs.Count && end - start <= MaximumMainlandSyllable) {
            context.Charge();
            int scalar = glyphs[end].Scalar;
            if (scalar == stacker && end + 1 < glyphs.Count && IsMainlandLetter(glyphs[end + 1].Scalar, script)) {
                if (khmer && stacks >= 2 && end > start) break;
                stacks++;
                end += 2;
            } else if (IsSyllableMark(scalar, script) || scalar is 0x200C or 0x200D) {
                end++;
                if (scalar == stacker) break;
            } else {
                break;
            }
        }
        return Math.Max(start + 1, end);
    }

    private bool TryReorderMainlandSyllable(List<GlyphToken> glyphs, int start, int end, int baseIndex,
        bool hasBase, bool khmer, List<GlyphToken> output, ScriptShapingContext context) {
        int cluster = glyphs[start].ClusterStart;
        var before = new List<GlyphToken>();
        var medial = new List<GlyphToken>();
        var after = new List<GlyphToken>();
        int belowVowelStart = -1;
        for (int index = hasBase ? baseIndex + 1 : baseIndex; index < end; index++) {
            context.Charge();
            GlyphToken token = glyphs[index].WithClusterStart(cluster);
            int scalar = token.Scalar;
            if (khmer) {
                if (scalar is >= 0x17C1 and <= 0x17C3) {
                    before.Add(token);
                    continue;
                }
                if (scalar is 0x17BE or 0x17BF or 0x17C0 or 0x17C4 or 0x17C5) {
                    int leftVowel = _reader.MapGlyph(0x17C1);
                    if (leftVowel <= 0) return false;
                    before.Add(new GlyphToken(leftVowel, string.Empty, token.TextIndex, 0x17C1,
                        isUnicodeContinuation: true, clusterStart: cluster));
                }
                if (scalar == KhmerCoeng && index + 1 < end && glyphs[index + 1].Scalar == KhmerRo) {
                    medial.Add(token);
                    medial.Add(glyphs[++index].WithClusterStart(cluster));
                    continue;
                }
            } else {
                if (scalar is 0x1031 or 0x1084) {
                    before.Add(token);
                    continue;
                }
                if (scalar == MyanmarMedialRa) {
                    medial.Add(token);
                    continue;
                }
                if (scalar is 0x1032 or 0x1036 && belowVowelStart >= 0) {
                    after.Insert(belowVowelStart, token);
                    belowVowelStart = -1;
                    continue;
                }
                bool isBelow = OfficeUnicodeTextData.GetIndicSyllabicCategory(scalar) == Category.VowelDependent
                    && OfficeUnicodeTextData.GetIndicPositionalCategory(scalar) == Position.Bottom;
                if (!isBelow) belowVowelStart = -1;
                else if (belowVowelStart < 0) belowVowelStart = after.Count;
            }
            after.Add(token);
        }

        output.AddRange(before);
        output.AddRange(medial);
        if (hasBase) {
            output.Add(glyphs[baseIndex].WithClusterStart(cluster));
        } else {
            int dottedCircle = _reader.MapGlyph(0x25CC);
            if (dottedCircle <= 0) return false;
            output.Add(new GlyphToken(dottedCircle, string.Empty, glyphs[start].TextIndex, 0x25CC,
                isUnicodeContinuation: true, clusterStart: cluster));
        }
        for (int index = start; index < baseIndex; index++)
            output.Add(glyphs[index].WithClusterStart(cluster));
        output.AddRange(after);
        return true;
    }

    private static bool IsKinzi(List<GlyphToken> glyphs, int index) =>
        index + 2 < glyphs.Count && glyphs[index].Scalar is 0x1004 or 0x101B or 0x105A
        && glyphs[index + 1].Scalar == MyanmarAsat && glyphs[index + 2].Scalar == MyanmarVirama;

    private static bool IsMainlandBase(int scalar, string script) =>
        scalar == 0x25CC || IsMainlandLetter(scalar, script) ||
        (OfficeSoutheastAsianProfiles.ScriptTag(scalar) == script &&
            OfficeUnicodeTextData.GetIndicSyllabicCategory(scalar) is Category.Number or Category.ConsonantPlaceholder);

    private static bool IsMainlandLetter(int scalar, string script) =>
        OfficeSoutheastAsianProfiles.ScriptTag(scalar) == script &&
        OfficeUnicodeTextData.GetIndicSyllabicCategory(scalar) is Category.Consonant or Category.VowelIndependent;

    private static bool IsSyllableMark(int scalar, string script) {
        if (script == "khmr") return scalar is >= 0x17B4 and <= 0x17D3 or 0x17DD;
        return scalar is >= 0xFE00 and <= 0xFE0F ||
            (OfficeSoutheastAsianProfiles.ScriptTag(scalar) == script &&
                (OfficeOpenTypeGlyphFilter.IsUnicodeMark(scalar) || scalar is 0xAA70 or 0xA9E6));
    }
}
