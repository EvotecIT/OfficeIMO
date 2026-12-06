namespace OfficeIMO.Drawing;

using Category = OfficeIndicSyllabicCategory;

internal sealed partial class OfficeOpenTypeSubstitution {
    private const int MaximumDevanagariSyllableGlyphs = 128;
    private const int Ra = 0x0930;
    private const int DottedCircle = 0x25CC;

    // Modern-script syllable and feature order:
    // https://learn.microsoft.com/en-us/typography/script-development/devanagari
    internal bool TryApplyDevanagariDefaults(List<GlyphToken> glyphs, ScriptShapingContext context) {
        List<ArabicFeatureLookup>? lookups = context.Lookups("dev2");
        if (lookups == null) return false;
        var basic = new List<ArabicFeatureLookup>();
        var presentation = new SortedDictionary<int, ArabicFeatureLookup>();
        foreach (ArabicFeatureLookup lookup in lookups) {
            context.Charge();
            if (lookup.Stage is "pres" or "abvs" or "blws" or "psts" or "haln" or "calt")
                presentation[lookup.LookupIndex] = lookup;
            else basic.Add(lookup);
        }

        var result = new List<GlyphToken>(glyphs.Count);
        for (int start = 0; start < glyphs.Count;) {
            context.Charge();
            OfficeDevanagariSyllables.Syllable range = OfficeDevanagariSyllables.Read(glyphs, start);
            if (range.End - start > MaximumDevanagariSyllableGlyphs) return false;
            List<GlyphToken> syllable = glyphs.GetRange(start, range.End - start);
            if (range.MissingBase) {
                int dottedCircle = _reader.MapGlyph(DottedCircle);
                if (dottedCircle <= 0) return false;
                GlyphToken mark = syllable[0];
                syllable.Insert(0, new GlyphToken(dottedCircle, string.Empty, mark.TextIndex, DottedCircle,
                    isUnicodeContinuation: true, clusterStart: mark.ClusterStart));
            }
            if (!ShapeDevanagariSyllable(syllable, basic, presentation.Values, context)) return false;
            foreach (GlyphToken glyph in syllable) {
                context.Charge();
                result.Add(glyph);
            }
            start = range.End;
        }
        glyphs.Clear();
        glyphs.AddRange(result);
        return true;
    }

    private bool ShapeDevanagariSyllable(List<GlyphToken> glyphs, List<ArabicFeatureLookup> basic,
        IEnumerable<ArabicFeatureLookup> presentation, ScriptShapingContext context) {
        int rephGlyph = GetDevanagariReph(glyphs, basic, context);
        bool reph = rephGlyph > 0;
        int visualStart = reph ? 2 : 0;
        int main = FindDevanagariBase(glyphs, visualStart, basic, context);
        int baseSource = glyphs[main].TextIndex;
        int rephSource = reph ? glyphs[0].TextIndex : -1;
        for (int index = visualStart; index < glyphs.Count; index++) {
            context.Charge();
            if (!OfficeDevanagariSyllables.IsPreBaseMatra(glyphs[index].Scalar)) continue;
            MoveDevanagariGlyph(glyphs, index, visualStart++);
        }

        foreach (ArabicFeatureLookup lookup in basic) {
            context.Charge();
            if (lookup.Stage == "rphf") {
                if (reph) ApplyIndependentlyFilteredLookup(glyphs, lookup, context, rephSource);
                continue;
            }
            if (lookup.Stage == "half" && !glyphs.Any(glyph => glyph.Scalar == 0x200D)) {
                int limit = FindDevanagariMainGlyph(glyphs, baseSource);
                if (limit == 0) continue;
                if (limit > 0) {
                    List<GlyphToken> half = glyphs.GetRange(0, limit);
                    ApplyDevanagariLookup(half, lookup, context);
                    glyphs.RemoveRange(0, limit);
                    glyphs.InsertRange(0, half);
                }
            } else {
                ApplyDevanagariLookup(glyphs, lookup, context);
            }
            if (glyphs.Count > MaximumDevanagariSyllableGlyphs) return false;
        }

        ReorderDevanagariMatra(glyphs, baseSource, context);
        if (reph && glyphs.Count > 1 && glyphs[0].TextIndex == rephSource && glyphs[0].GlyphId == rephGlyph)
            ReorderDevanagariReph(glyphs, baseSource, context);

        foreach (ArabicFeatureLookup lookup in presentation) {
            ApplyDevanagariLookup(glyphs, lookup, context);
            if (glyphs.Count > MaximumDevanagariSyllableGlyphs) return false;
        }
        return glyphs.Count > 0;
    }

    private static Category DevanagariCategory(GlyphToken glyph) =>
        OfficeUnicodeTextData.GetDevanagariSyllabicCategory(glyph.Scalar);

    private int GetDevanagariReph(List<GlyphToken> glyphs, List<ArabicFeatureLookup> basic, ScriptShapingContext context) {
        if (glyphs.Count < 3 || glyphs[0].Scalar != Ra || DevanagariCategory(glyphs[1]) != Category.Virama ||
            OfficeDevanagariSyllables.IsJoinControl(DevanagariCategory(glyphs[2]))) return -1;
        List<GlyphToken> pair = glyphs.GetRange(0, 2);
        foreach (ArabicFeatureLookup lookup in basic) {
            context.Charge();
            if (lookup.Stage is "locl" or "ccmp" or "rphf") ApplyDevanagariLookup(pair, lookup, context);
        }
        return pair.Count == 1 ? pair[0].GlyphId : -1;
    }

    private int FindDevanagariBase(List<GlyphToken> glyphs, int start, List<ArabicFeatureLookup> basic, ScriptShapingContext context) {
        for (int index = glyphs.Count - 1; index > start; index--) {
            context.Charge();
            if (!OfficeDevanagariSyllables.IsConsonant(DevanagariCategory(glyphs[index]))) continue;
            if (DevanagariCategory(glyphs[index - 1]) != Category.Virama ||
                !HasDevanagariNonBaseForm(glyphs, index, basic, context)) return index;
        }
        return Math.Min(start, glyphs.Count - 1);
    }

    private bool HasDevanagariNonBaseForm(List<GlyphToken> glyphs, int index, List<ArabicFeatureLookup> basic,
        ScriptShapingContext context) {
        // Modern Indic tags describe these forms using virama followed by the consonant.
        // Query the selected language system's font substitutions before choosing a base.
        int length = index + 1 < glyphs.Count && DevanagariCategory(glyphs[index + 1]) == Category.Nukta ? 3 : 2;
        List<GlyphToken> input = glyphs.GetRange(index - 1, length);
        foreach (ArabicFeatureLookup lookup in basic) {
            context.Charge();
            if (lookup.Stage is "locl" or "ccmp" or "nukt") ApplyDevanagariLookup(input, lookup, context);
        }
        foreach (ArabicFeatureLookup lookup in basic) {
            context.Charge();
            if (lookup.Stage is not ("blwf" or "pstf" or "pref")) continue;
            var pair = new List<GlyphToken>(input);
            ApplyDevanagariLookup(pair, lookup, context);
            if (pair.Count != input.Count) return true;
            for (int glyph = 0; glyph < pair.Count; glyph++)
                if (pair[glyph].GlyphId != input[glyph].GlyphId) return true;
        }
        return false;
    }

    private static int FindDevanagariMainGlyph(List<GlyphToken> glyphs, int sourceIndex) =>
        glyphs.FindIndex(glyph => OfficeDevanagariSyllables.IsConsonant(DevanagariCategory(glyph)) &&
            (glyph.TextIndex == sourceIndex || glyph.LigatureComponentTextIndexes?.Contains(sourceIndex) == true));

    private void ApplyDevanagariLookup(List<GlyphToken> glyphs, ArabicFeatureLookup lookup, ScriptShapingContext context) {
        context.Charge();
        ApplyIndependentlyFilteredLookup(glyphs, lookup, context);
    }

    private static void ReorderDevanagariMatra(List<GlyphToken> glyphs, int sourceIndex, ScriptShapingContext context) {
        int main = FindDevanagariMainGlyph(glyphs, sourceIndex);
        if (main < 1) return;
        int matra = glyphs.FindIndex(0, main, glyph => OfficeDevanagariSyllables.IsPreBaseMatra(glyph.Scalar));
        if (matra < 0) return;
        int target = matra;
        for (int index = matra + 1; index < main; index++) {
            context.Charge();
            if (DevanagariCategory(glyphs[index]) == Category.Virama)
                target = AfterDevanagariJoinControls(glyphs, index, main);
        }
        MoveDevanagariGlyph(glyphs, matra, target);
        MergeDevanagariClusters(glyphs, target, main, context);
    }

    private static void ReorderDevanagariReph(List<GlyphToken> glyphs, int sourceIndex, ScriptShapingContext context) {
        int main = FindDevanagariMainGlyph(glyphs, sourceIndex);
        if (main < 1) return;
        int target = main;
        for (int index = 1; index < main; index++) {
            context.Charge();
            if (DevanagariCategory(glyphs[index]) != Category.Virama) continue;
            target = AfterDevanagariJoinControls(glyphs, index, main);
            break;
        }
        if (target == main) {
            for (int index = main + 1; index < glyphs.Count; index++) {
                context.Charge();
                Category category = DevanagariCategory(glyphs[index]);
                if (category is not (Category.Nukta or Category.VowelDependent)) break;
                target = index;
            }
        }
        MergeDevanagariClusters(glyphs, 0, target, context);
        MoveDevanagariGlyph(glyphs, 0, target);
    }

    private static int AfterDevanagariJoinControls(List<GlyphToken> glyphs, int virama, int limit) {
        int target = virama;
        while (target + 1 < limit && OfficeDevanagariSyllables.IsJoinControl(DevanagariCategory(glyphs[target + 1])))
            target++;
        return target;
    }

    private static void MoveDevanagariGlyph(List<GlyphToken> glyphs, int from, int to) {
        if (from == to) return;
        GlyphToken moved = glyphs[from];
        glyphs.RemoveAt(from);
        glyphs.Insert(to, moved);
    }

    private static void MergeDevanagariClusters(List<GlyphToken> glyphs, int start, int end, ScriptShapingContext context) {
        int cluster = glyphs[start].ClusterStart;
        for (int index = start; index <= end; index++) {
            context.Charge();
            cluster = Math.Min(cluster, glyphs[index].ClusterStart);
        }
        for (int index = start; index <= end; index++) glyphs[index] = glyphs[index].WithClusterStart(cluster);
    }
}
