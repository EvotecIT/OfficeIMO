using System.Text;

using Category = OfficeIMO.Drawing.OfficeIndicSyllabicCategory;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeManagedTextShapingProvider {
    private static bool ContainsIndic(string text) {
        for (int index = 0; index < text.Length;) {
            int scalar = ReadScalar(text, ref index);
            if (OfficeIndicProfiles.IsIndic(scalar)) return true;
        }
        return false;
    }

    // A grapheme can contain two Devanagari consonants whose glyphs remain distinct.
    // Keep ownership at scalar granularity until the syllable shaper forms a substitution
    // or reorders glyphs across source boundaries.
    private static bool TryMapIndicCluster(string original, int sourceStart,
        IOfficeFontProgram font, OfficeOpenTypeReader reader, OfficeTextShapingRequest request,
        Dictionary<int, bool> blankGlyphs, List<OfficeOpenTypeSubstitution.GlyphToken> tokens) {
        int first = tokens.Count;
        int clusterStart = sourceStart;
        for (int index = 0; index < original.Length;) {
            request.CancellationToken.ThrowIfCancellationRequested();
            int start = index;
            ReadScalar(original, ref index);
            string source = original.Substring(start, index - start);
            int[] scalars;
            try { scalars = OfficeUnicodeBidi.ToScalars(source.Normalize(NormalizationForm.FormD), out _); }
            catch (ArgumentException) { return false; }
            if (tokens.Count - first + scalars.Length > MaximumNormalizedClusterScalars) return false;
            int textIndex = checked(sourceStart + start);
            for (int component = 0; component < scalars.Length; component++) {
                int scalar = scalars[component];
                int glyph = reader.MapGlyph(scalar);
                if (glyph <= 0) {
                    if (!OfficeManagedTextShaper.IsNonPaintingControl(scalar) ||
                        !TryMapBlankControl(font, scalar, request, blankGlyphs, out glyph)) return false;
                }
                Category category = OfficeUnicodeTextData.GetIndicSyllabicCategory(scalar);
                if (component == 0 && !OfficeIndicSyllables.IsMark(category) && category != Category.Joiner &&
                    !OfficeOpenTypeGlyphFilter.IsUnicodeMark(scalar))
                    clusterStart = textIndex;
                var token = new OfficeOpenTypeSubstitution.GlyphToken(glyph, component == 0 ? source : string.Empty,
                    textIndex, scalar, isUnicodeContinuation: component != 0, clusterStart: clusterStart);
                byte order = OfficeUnicodeTextData.GetCanonicalCombiningClass(scalar);
                int target = tokens.Count;
                if (order != 0) {
                    while (target > first && OfficeUnicodeTextData.GetCanonicalCombiningClass(tokens[target - 1].Scalar) > order)
                        target--;
                }
                tokens.Insert(target, token);
            }
        }
        return true;
    }

    // Reordered glyphs can combine out of source order. The first painted glyph of
    // an Indic cluster owns its contiguous logical source, as required by renderers.
    private static Dictionary<int, int> GetIndicSourceSpans(
        IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> tokens, int[] clusters, OfficeTextShapingRequest request) {
        var all = new SortedSet<int>();
        var spans = new Dictionary<int, int>();
        for (int index = 0; index < clusters.Length; index++) {
            request.CancellationToken.ThrowIfCancellationRequested();
            int cluster = clusters[index];
            all.Add(cluster);
            int scalar = tokens[index].Scalar;
            if (OfficeIndicProfiles.IsIndic(scalar) || OfficeSoutheastAsianProfiles.ScriptTag(scalar) is string script
                && OfficeSoutheastAsianProfiles.IsMainlandSyllableTag(script)) spans[cluster] = 0;
        }
        int end = request.Text.Length;
        foreach (int cluster in all.Reverse()) {
            request.CancellationToken.ThrowIfCancellationRequested();
            if (spans.ContainsKey(cluster)) spans[cluster] = end - cluster;
            end = cluster;
        }
        return spans;
    }
}
