using System.Text;

using Category = OfficeIMO.Drawing.OfficeIndicSyllabicCategory;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeManagedTextShapingProvider {
    private static bool ContainsDevanagari(string text) {
        for (int index = 0; index < text.Length;) {
            int scalar = ReadScalar(text, ref index);
            if (IsDevanagariShapingScalar(scalar)) return true;
        }
        return false;
    }

    private static bool IsDevanagariShapingScalar(int scalar) =>
        scalar >= 0x0900 && OfficeUnicodeTextData.IsDevanagariScalar(scalar);

    // A grapheme can contain two Devanagari consonants whose glyphs remain distinct.
    // Keep ownership at scalar granularity until the syllable shaper forms a substitution
    // or reorders glyphs across source boundaries.
    private static bool TryMapDevanagariCluster(string original, int sourceStart,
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
                Category category = OfficeUnicodeTextData.GetDevanagariSyllabicCategory(scalar);
                if (component == 0 && !OfficeDevanagariSyllables.IsMark(category) && category != Category.Joiner)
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
}
