namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubstitution {
    /// <summary>Places the nasal component of SARA AM below existing above-base marks, then runs font substitutions.</summary>
    internal bool TryApplyThaiLaoDefaults(List<GlyphToken> glyphs, string script, ScriptShapingContext context) {
        List<ArabicFeatureLookup>? lookups = context.Lookups(script);
        if (lookups == null) return false;
        for (int index = 0; index < glyphs.Count; index++) {
            context.Charge();
            GlyphToken token = glyphs[index];
            if (token.Scalar != 0x0E33 && token.Scalar != 0x0EB3) continue;
            // OpenType Thai and Lao character analysis places the decomposed
            // NIKHAHIT/NIGGAHITA below preceding tone marks, retaining SARA AA.
            int nasalScalar = token.Scalar + 0x1A;
            int vowelScalar = token.Scalar - 1;
            int nasal = _reader.MapGlyph(nasalScalar), vowel = _reader.MapGlyph(vowelScalar);
            if (nasal <= 0 || vowel <= 0) return false;
            int beforeMarks = index;
            int cluster = token.ClusterStart;
            while (beforeMarks > 0 && OfficeSoutheastAsianProfiles.IsAboveMark(glyphs[beforeMarks - 1].Scalar)) {
                context.Charge();
                cluster = Math.Min(cluster, glyphs[--beforeMarks].ClusterStart);
            }
            glyphs[index] = new GlyphToken(vowel, string.Empty, token.TextIndex, vowelScalar,
                isUnicodeContinuation: true, clusterStart: cluster);
            ChargeOperations(ref context.Operations, glyphs.Count - beforeMarks);
            glyphs.Insert(beforeMarks, new GlyphToken(nasal, token.UnicodeText, token.TextIndex, nasalScalar,
                token.IsUnicodeContinuation, cluster));
            index++;
        }
        foreach (ArabicFeatureLookup lookup in lookups) {
            context.Charge();
            ApplyIndependentlyFilteredLookup(glyphs, lookup, context);
        }
        return true;
    }
}
