namespace OfficeIMO.Drawing;

using Category = OfficeIndicSyllabicCategory;

internal sealed partial class OfficeOpenTypeSubstitution {
    private const int MaximumIndicSyllableGlyphs = 128;
    private const int DottedCircle = 0x25CC;

    // Modern-script syllable and feature order:
    // https://learn.microsoft.com/en-us/typography/script-development/devanagari
    internal bool TryApplyIndicDefaults(List<GlyphToken> glyphs, string script, ScriptShapingContext context) {
        List<ArabicFeatureLookup>? lookups = context.Lookups(script);
        if (lookups == null) return false;
        var basic = new List<ArabicFeatureLookup>();
        var presentation = new SortedDictionary<int, ArabicFeatureLookup>();
        foreach (ArabicFeatureLookup lookup in lookups) {
            context.Charge();
            if (lookup.Stage is "init" or "pres" or "abvs" or "blws" or "psts" or "haln" or "calt")
                presentation[lookup.LookupIndex] = lookup;
            else basic.Add(lookup);
        }

        var result = new List<GlyphToken>(glyphs.Count);
        for (int start = 0; start < glyphs.Count;) {
            context.Charge();
            OfficeIndicSyllables.Syllable range = OfficeIndicSyllables.Read(glyphs, start, script);
            if (range.End - start > MaximumIndicSyllableGlyphs) return false;
            List<GlyphToken> syllable = glyphs.GetRange(start, range.End - start);
            if (range.MissingBase) {
                int dottedCircle = _reader.MapGlyph(DottedCircle);
                if (dottedCircle <= 0) return false;
                GlyphToken mark = syllable[0];
                syllable.Insert(0, new GlyphToken(dottedCircle, string.Empty, mark.TextIndex, DottedCircle,
                    isUnicodeContinuation: true, clusterStart: mark.ClusterStart));
            }
            if (!ShapeIndicSyllable(syllable, script, basic, presentation.Values, context)) return false;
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

    private bool ShapeIndicSyllable(List<GlyphToken> glyphs, string script, List<ArabicFeatureLookup> basic,
        IEnumerable<ArabicFeatureLookup> presentation, ScriptShapingContext context) {
        int firstSource = glyphs[0].TextIndex;
        NormalizeKannadaInitialRa(glyphs, script);
        (int rephLength, int rephSourceLength) = GetIndicReph(glyphs, script, basic, context);
        int main = FindIndicBase(glyphs, rephLength, basic, context);
        int baseSource = glyphs[main].TextIndex;
        int rephSource = rephLength != 0 ? glyphs[0].TextIndex : -1;
        MovePreBaseMatrasToFront(glyphs, rephLength, context);

        int preBaseSource = -1;
        bool rephFormed = false;
        foreach (ArabicFeatureLookup lookup in basic) {
            context.Charge();
            if (lookup.Stage == "pref") {
                if (preBaseSource < 0) preBaseSource = ApplyIndicPreBaseConsonant(glyphs, baseSource, lookup, context);
            } else if (lookup.Stage == "rphf") {
                if (rephSource >= 0)
                    rephFormed |= ApplyIndicRephLookup(glyphs, lookup, context, rephSource, rephSourceLength);
            } else if (lookup.Stage == "half" && !glyphs.Any(glyph => glyph.Scalar == 0x200D)) {
                int limit = FindIndicMainGlyph(glyphs, baseSource);
                if (limit > 0)
                    ApplyIndependentlyFilteredLookup(glyphs, lookup, context, sourceLimit: glyphs[limit].TextIndex);
            } else {
                ApplyIndicLookup(glyphs, lookup, context);
            }
            if (glyphs.Count > MaximumIndicSyllableGlyphs) return false;
        }

        ReorderIndicMatra(glyphs, baseSource, context);
        MoveIndicMarksBeforeSubjoined(glyphs, baseSource, script, context);
        if (rephFormed && glyphs.Count > 1 && glyphs[0].TextIndex == rephSource)
            ReorderIndicReph(glyphs, baseSource, script, context);
        if (preBaseSource >= 0) ReorderIndicPreBaseConsonant(glyphs, baseSource, preBaseSource, context);

        foreach (ArabicFeatureLookup lookup in presentation) {
            if (lookup.Stage == "init") {
                if (OfficeIndicSyllables.IsPreBaseMatra(glyphs[0].Scalar) && context.IsWordStart(firstSource))
                    ApplyIndependentlyFilteredLookup(glyphs, lookup, context, sourceIndex: glyphs[0].TextIndex);
            } else {
                ApplyIndicLookup(glyphs, lookup, context);
            }
            if (glyphs.Count > MaximumIndicSyllableGlyphs) return false;
        }
        return glyphs.Count > 0;
    }

    private static void MovePreBaseMatrasToFront(List<GlyphToken> glyphs, int start, ScriptShapingContext context) {
        for (int index = start; index < glyphs.Count; index++) {
            context.Charge();
            if (OfficeIndicSyllables.IsPreBaseMatra(glyphs[index].Scalar)) MoveIndicGlyph(glyphs, index, start++);
        }
    }

    private int ApplyIndicPreBaseConsonant(List<GlyphToken> glyphs, int sourceIndex, ArabicFeatureLookup lookup,
        ScriptShapingContext context) {
        int main = FindIndicMainGlyph(glyphs, sourceIndex);
        if (main < 0) return -1;
        // Only a form actually produced by pref can move before the base.
        for (int index = main + 1; index + 1 < glyphs.Count; index++) {
            context.Charge();
            GlyphToken first = glyphs[index];
            if (IndicCategory(first) != Category.Virama || !OfficeIndicSyllables.IsConsonant(IndicCategory(glyphs[index + 1])))
                continue;
            int count = glyphs.Count;
            ApplyIndependentlyFilteredLookup(glyphs, lookup, context, sourceIndex: first.TextIndex);
            if (glyphs.Count == count && glyphs[index].GlyphId == first.GlyphId) continue;
            if (glyphs.Count != count - 1 || glyphs[index].TextIndex != first.TextIndex)
                throw new InvalidDataException("A pre-base Indic substitution must produce one glyph from the virama and consonant.");
            return first.TextIndex;
        }
        return -1;
    }

    private static void ReorderIndicPreBaseConsonant(List<GlyphToken> glyphs, int sourceIndex, int preBaseSource,
        ScriptShapingContext context) {
        int main = FindIndicMainGlyph(glyphs, sourceIndex);
        int from = glyphs.FindIndex(glyph => glyph.TextIndex == preBaseSource);
        if (main < 0 || from <= main) return;
        MergeIndicClusters(glyphs, main, from, context);
        MoveIndicGlyph(glyphs, from, main);
    }

    private static void NormalizeKannadaInitialRa(List<GlyphToken> glyphs, string script) {
        if (glyphs.Count < 4 || IndicCategory(glyphs[1]) != Category.Virama ||
            !OfficeIndicProfiles.IsKannadaInitialRa(glyphs[0].Scalar, glyphs[2].Scalar, script)) return;
        // The font sees the joiner before the contiguous virama and consonant. The
        // virama owns the original two scalars, even if a later GSUB ligature consumes it.
        GlyphToken virama = glyphs[1], joiner = glyphs[2];
        glyphs[1] = joiner.WithSource(string.Empty, continuation: true);
        glyphs[2] = virama.WithSource(virama.UnicodeText + joiner.UnicodeText, continuation: false);
    }

    private static Category IndicCategory(GlyphToken glyph) =>
        OfficeUnicodeTextData.GetIndicSyllabicCategory(glyph.Scalar);

    private (int GlyphCount, int SourceLength) GetIndicReph(List<GlyphToken> glyphs, string script, List<ArabicFeatureLookup> basic,
        ScriptShapingContext context) {
        if (glyphs.Count < 3 || !OfficeIndicProfiles.IsRa(glyphs[0].Scalar, script) || IndicCategory(glyphs[1]) != Category.Virama)
            return default;
        bool explicitReph = OfficeIndicProfiles.IsExplicitReph(glyphs[0].Scalar, glyphs[2].Scalar, script);
        if (!explicitReph && (script == "tel2" || OfficeIndicSyllables.IsJoinControl(IndicCategory(glyphs[2]))))
            return default;
        int length = explicitReph ? 3 : 2;
        if (glyphs.Count <= length) return default;
        int source = glyphs[0].TextIndex;
        int sourceLength = glyphs[length].TextIndex - source;
        var probe = new List<GlyphToken>(glyphs);
        MovePreBaseMatrasToFront(probe, length, context);
        bool formed = false;
        foreach (ArabicFeatureLookup lookup in basic) {
            context.Charge();
            if (lookup.Stage is "locl" or "ccmp" or "nukt" or "akhn") ApplyIndicLookup(probe, lookup, context);
            else if (lookup.Stage == "rphf")
                formed |= ApplyIndicRephLookup(probe, lookup, context, source, sourceLength);
            if (probe.Count > MaximumIndicSyllableGlyphs) return default;
        }
        return formed ? (length, sourceLength) : default;
    }

    private bool ApplyIndicRephLookup(List<GlyphToken> glyphs, ArabicFeatureLookup lookup, ScriptShapingContext context,
        int source, int sourceLength) {
        if (glyphs.Count == 0 || glyphs[0].TextIndex != source) return false;
        GlyphToken before = glyphs[0];
        ApplyIndependentlyFilteredLookup(glyphs, lookup, context, source);
        GlyphToken after = glyphs[0];
        // The selected rphf lookup itself must change the glyph that owns RA and
        // virama. Other glyphs are still visible as context for a chained lookup.
        return after.TextIndex == source && after.UnicodeText.Length == sourceLength &&
            (after.GlyphId != before.GlyphId || after.UnicodeText.Length != before.UnicodeText.Length);
    }

    private int FindIndicBase(List<GlyphToken> glyphs, int start, List<ArabicFeatureLookup> basic, ScriptShapingContext context) {
        for (int index = glyphs.Count - 1; index > start; index--) {
            context.Charge();
            if (!OfficeIndicSyllables.IsConsonant(IndicCategory(glyphs[index]))) continue;
            if (IndicCategory(glyphs[index - 1]) != Category.Virama ||
                !HasIndicNonBaseForm(glyphs, index, basic, context)) return index;
        }
        return Math.Min(start, glyphs.Count - 1);
    }

    private bool HasIndicNonBaseForm(List<GlyphToken> glyphs, int index, List<ArabicFeatureLookup> basic,
        ScriptShapingContext context) {
        // Modern Indic tags describe these forms using virama followed by the consonant.
        // Query the selected language system's font substitutions before choosing a base.
        int length = index + 1 < glyphs.Count && IndicCategory(glyphs[index + 1]) == Category.Nukta ? 3 : 2;
        List<GlyphToken> input = glyphs.GetRange(index - 1, length);
        foreach (ArabicFeatureLookup lookup in basic) {
            context.Charge();
            if (lookup.Stage is "locl" or "ccmp" or "nukt") ApplyIndicLookup(input, lookup, context);
        }
        foreach (ArabicFeatureLookup lookup in basic) {
            context.Charge();
            if (lookup.Stage is not ("blwf" or "pstf" or "pref")) continue;
            var pair = new List<GlyphToken>(input);
            ApplyIndicLookup(pair, lookup, context);
            if (pair.Count != input.Count) return true;
            for (int glyph = 0; glyph < pair.Count; glyph++)
                if (pair[glyph].GlyphId != input[glyph].GlyphId) return true;
        }
        return false;
    }

    private static int FindIndicMainGlyph(List<GlyphToken> glyphs, int sourceIndex) =>
        glyphs.FindIndex(glyph => OfficeIndicSyllables.IsConsonant(IndicCategory(glyph)) &&
            (glyph.TextIndex == sourceIndex || glyph.LigatureComponentTextIndexes?.Contains(sourceIndex) == true));

    private void ApplyIndicLookup(List<GlyphToken> glyphs, ArabicFeatureLookup lookup, ScriptShapingContext context) {
        context.Charge();
        ApplyIndependentlyFilteredLookup(glyphs, lookup, context);
    }

    private static void ReorderIndicMatra(List<GlyphToken> glyphs, int sourceIndex, ScriptShapingContext context) {
        int main = FindIndicMainGlyph(glyphs, sourceIndex);
        if (main < 1) return;
        int matra = glyphs.FindIndex(0, main, glyph => OfficeIndicSyllables.IsPreBaseMatra(glyph.Scalar));
        if (matra < 0) return;
        int target = matra;
        for (int index = matra + 1; index < main; index++) {
            context.Charge();
            if (IndicCategory(glyphs[index]) == Category.Virama)
                target = AfterIndicJoinControls(glyphs, index, main);
        }
        MoveIndicGlyph(glyphs, matra, target);
        MergeIndicClusters(glyphs, target, main, context);
    }

    private static void MoveIndicMarksBeforeSubjoined(List<GlyphToken> glyphs, int sourceIndex, string script, ScriptShapingContext context) {
        int main = FindIndicMainGlyph(glyphs, sourceIndex);
        if (main < 0) return;
        int target = main + 1;
        while (target < glyphs.Count && IndicCategory(glyphs[target]) == Category.Nukta) {
            context.Charge();
            target++;
        }
        for (int index = target; index < glyphs.Count; index++) {
            context.Charge();
            if (!OfficeIndicProfiles.MovesBeforeSubjoined(glyphs[index].Scalar, script)) continue;
            MergeIndicClusters(glyphs, target, index, context);
            MoveIndicGlyph(glyphs, index, target++);
        }
    }

    private static void ReorderIndicReph(List<GlyphToken> glyphs, int sourceIndex, string script, ScriptShapingContext context) {
        int main = FindIndicMainGlyph(glyphs, sourceIndex);
        if (main < 1) return;
        int target = main;
        for (int index = 1; index < main; index++) {
            context.Charge();
            if (IndicCategory(glyphs[index]) != Category.Virama) continue;
            target = AfterIndicJoinControls(glyphs, index, main);
            break;
        }
        if (target == main) {
            for (int index = main + 1; index < glyphs.Count; index++) {
                context.Charge();
                Category category = IndicCategory(glyphs[index]);
                if (category is not (Category.Nukta or Category.VowelDependent)) break;
                int scalar = glyphs[index].Scalar;
                if (script == "ory2" && category != Category.Nukta && scalar != 0x0B56) break;
                if (script == "bng2" && OfficeUnicodeTextData.GetIndicPositionalCategory(scalar) == OfficeIndicPositionalCategory.Right) break;
                target = index;
            }
        }
        MergeIndicClusters(glyphs, 0, target, context);
        MoveIndicGlyph(glyphs, 0, target);
    }

    private static int AfterIndicJoinControls(List<GlyphToken> glyphs, int virama, int limit) {
        int target = virama;
        while (target + 1 < limit && OfficeIndicSyllables.IsJoinControl(IndicCategory(glyphs[target + 1])))
            target++;
        return target;
    }

    private static void MoveIndicGlyph(List<GlyphToken> glyphs, int from, int to) {
        if (from == to) return;
        GlyphToken moved = glyphs[from];
        glyphs.RemoveAt(from);
        glyphs.Insert(to, moved);
    }

    private static void MergeIndicClusters(List<GlyphToken> glyphs, int start, int end, ScriptShapingContext context) {
        int cluster = glyphs[start].ClusterStart;
        for (int index = start; index <= end; index++) {
            context.Charge();
            cluster = Math.Min(cluster, glyphs[index].ClusterStart);
        }
        for (int index = start; index <= end; index++) glyphs[index] = glyphs[index].WithClusterStart(cluster);
    }
}
