namespace OfficeIMO.Drawing;

using Category = OfficeIndicSyllabicCategory;

internal sealed partial class OfficeOpenTypeSubstitution {
    private const int SinhalaRa = 0x0DBB;
    private const int ZeroWidthJoiner = 0x200D;

    /// <summary>
    /// Forms Sinhala syllables. Unlike the other Indic scripts, al-lakuna alone keeps both consonants whole: only
    /// al-lakuna with a zero width joiner asks the font for a conjunct, repaya, rakaransaya or yansaya.
    /// https://learn.microsoft.com/en-us/typography/script-development/sinhala
    /// </summary>
    internal bool TryApplySinhalaDefaults(List<GlyphToken> glyphs, ScriptShapingContext context) {
        List<ArabicFeatureLookup>? lookups = context.Lookups("sinh");
        if (lookups == null) return false;
        // Lookups of one stage run in the font's lookup order, whichever of the features lists them.
        List<ArabicFeatureLookup> Stage(params string[] features) {
            var stage = new SortedDictionary<int, ArabicFeatureLookup>();
            foreach (ArabicFeatureLookup lookup in lookups) {
                context.Charge();
                if (Array.IndexOf(features, lookup.Stage) >= 0) stage[lookup.LookupIndex] = lookup;
            }
            return stage.Values.ToList();
        }
        List<ArabicFeatureLookup> initial = Stage("locl", "ccmp"), reph = Stage("rphf"),
            forms = Stage("akhn", "blwf", "pstf", "vatu"), presentation = Stage("pres", "abvs", "blws", "psts"),
            typographic = Stage("calt", "clig", "liga");

        var result = new List<GlyphToken>(glyphs.Count);
        for (int start = 0; start < glyphs.Count;) {
            context.Charge();
            int end = FindSinhalaSyllableEnd(glyphs, start, context, out bool missingBase);
            if (end - start > MaximumIndicSyllableGlyphs) return false;
            int cluster = glyphs[start].ClusterStart;
            var syllable = new List<GlyphToken>(end - start + 1);
            if (missingBase) {
                int dottedCircle = _reader.MapGlyph(DottedCircle);
                if (dottedCircle <= 0) return false;
                syllable.Add(new GlyphToken(dottedCircle, string.Empty, glyphs[start].TextIndex, DottedCircle,
                    isUnicodeContinuation: true, clusterStart: cluster));
            }
            for (int index = start; index < end; index++) syllable.Add(glyphs[index].WithClusterStart(cluster));

            Apply(syllable, initial);
            bool startsWithRepaya = syllable.Count > 3 && syllable[0].Scalar == SinhalaRa
                && IndicCategory(syllable[1]) == Category.Virama && syllable[2].Scalar == ZeroWidthJoiner;
            int beforeRepaya = syllable.Count;
            if (startsWithRepaya) {
                foreach (ArabicFeatureLookup lookup in reph)
                    ApplyIndependentlyFilteredLookup(syllable, lookup, context, sourceIndex: syllable[0].TextIndex);
            }
            bool repaya = syllable.Count < beforeRepaya;
            Apply(syllable, forms);
            if (repaya) {
                // Some fonts join repaya to the letter that follows it in the text, so try that before moving it.
                int beforeJoining = syllable.Count;
                foreach (ArabicFeatureLookup lookup in presentation)
                    ApplyIndependentlyFilteredLookup(syllable, lookup, context, sourceIndex: syllable[0].TextIndex);
                repaya = syllable.Count == beforeJoining;
            }
            if (repaya) {
                // Repaya sits over the consonants, before the vowel signs that follow them.
                int target = 0;
                while (target + 1 < syllable.Count && !IsSinhalaSign(syllable[target + 1])) { context.Charge(); target++; }
                MoveIndicGlyph(syllable, 0, target);
            }
            // A left vowel sign precedes the consonants it belongs to, after any visible al-lakuna.
            int first = 0;
            for (int index = 0; index < syllable.Count; index++) {
                context.Charge();
                GlyphToken glyph = syllable[index];
                if (IndicCategory(glyph) == Category.Virama && glyph.LigatureComponentTextIndexes == null
                    && glyph.UnicodeText.Length <= 1) first = index + 1;
                else if (glyph.Scalar == ZeroWidthJoiner && first == index) first = index + 1;
                else if (OfficeIndicSyllables.IsPreBaseMatra(glyph.Scalar)) MoveIndicGlyph(syllable, index, first++);
            }
            Apply(syllable, presentation);
            if (syllable.Count > MaximumIndicSyllableGlyphs) return false;
            result.AddRange(syllable);
            start = end;
        }
        Apply(result, typographic);
        glyphs.Clear();
        glyphs.AddRange(result);
        return true;

        void Apply(List<GlyphToken> target, List<ArabicFeatureLookup> stage) {
            foreach (ArabicFeatureLookup lookup in stage) {
                context.Charge();
                ApplyIndependentlyFilteredLookup(target, lookup, context);
            }
        }
    }

    private static bool IsSinhalaSign(GlyphToken glyph) {
        Category category = IndicCategory(glyph);
        return category == Category.Virama ? glyph.UnicodeText.Length <= 1 : OfficeIndicSyllables.IsMark(category);
    }

    private static int FindSinhalaSyllableEnd(List<GlyphToken> glyphs, int start, ScriptShapingContext context, out bool missingBase) {
        Category Kind(int index) => index < glyphs.Count ? IndicCategory(glyphs[index]) : Category.Other;
        bool Joins(int index) => index < glyphs.Count && glyphs[index].Scalar == ZeroWidthJoiner;
        Category category = Kind(start);
        missingBase = OfficeIndicSyllables.IsMark(category);
        int next = start;
        if (OfficeIndicSyllables.IsConsonant(category)) {
            next++;
            // Al-lakuna then joiner forms conjuncts; joiner then al-lakuna makes the letters touch.
            while ((Kind(next) == Category.Virama && Joins(next + 1) || Joins(next) && Kind(next + 1) == Category.Virama)
                && OfficeIndicSyllables.IsConsonant(Kind(next + 2))) {
                context.Charge();
                next += 3;
            }
        } else if (!missingBase) {
            next++;
            if (category is not (Category.VowelIndependent or Category.ConsonantPlaceholder)) return next;
        }
        while (OfficeIndicSyllables.IsMark(Kind(next))) {
            context.Charge();
            next++;
        }
        if (next > start && Kind(next - 1) == Category.Virama && OfficeIndicSyllables.IsJoinControl(Kind(next))) next++;
        return next;
    }
}
