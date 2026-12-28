namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubstitution {
    private int ReadMarkFilteringSet(int lookup, int subtableCount, ushort flags) {
        if ((flags & 0x10) == 0) return -1;
        int offset = lookup + 6 + subtableCount * 2;
        Ensure(offset, 2);
        return _reader.ReadUInt16(offset);
    }

    private GlyphSkipping CreateGlyphSkipping(int lookupIndex, OfficeOpenTypeGlyphFilter filter) {
        int lookup = Relative(_lookupList, _reader.ReadUInt16(_lookupList + 2 + lookupIndex * 2), 6);
        ushort flags = _reader.ReadUInt16(lookup + 2);
        return new GlyphSkipping(filter, flags, ReadMarkFilteringSet(lookup, _reader.ReadUInt16(lookup + 4), flags));
    }

    private void ApplyIndependentlyFilteredLookup(List<GlyphToken> glyphs, ArabicFeatureLookup feature, ScriptShapingContext context, int sourceIndex = -1, int sourceLimit = int.MaxValue,
        string?[]? joining = null) {
        GlyphSkipping? skipping = null;
        if (feature.RequiresGlyphFiltering || context.HasVariationSelectors) {
            skipping = CreateGlyphSkipping(feature.LookupIndex, context.Filter);
            if (feature.FormsLigatures) NumberGlyphs(glyphs, ref context.Operations);
        }
        if (feature.JoiningForm != null) {
            ApplyJoiningLookup(glyphs, feature, context, joining!, skipping);
            return;
        }
        if (sourceIndex < 0) {
            ApplyLookup(glyphs, feature.LookupIndex, feature.Value, context.CancellationToken, ref context.Operations, skipping, sourceLimit);
            return;
        }
        for (int index = 0; index < glyphs.Count; index++) {
            if (glyphs[index].TextIndex != sourceIndex || skipping != null && skipping.Ignores(glyphs[index], ref context.Operations)) continue;
            ApplyLookupAt(glyphs, index, feature.LookupIndex, feature.Value, context.CancellationToken, ref context.Operations, 0, skipping: skipping);
            return;
        }
    }

    private void ApplyJoiningLookup(List<GlyphToken> glyphs, ArabicFeatureLookup feature, ScriptShapingContext context,
        string?[] joining, GlyphSkipping? skipping) {
        for (int index = 0; index < glyphs.Count;) {
            context.Charge();
            GlyphToken token = glyphs[index];
            // A normalized mark shares its original base's source index. It
            // must not inherit that letter's init/medi/fina substitution mask.
            int advance = (uint)token.TextIndex < (uint)joining.Length && joining[token.TextIndex] == feature.JoiningForm
                && !OfficeOpenTypeGlyphFilter.IsUnicodeMark(token.Scalar)
                && context.Filter.GetGlyphClass(token.GlyphId, token.Scalar, token.LigatureComponentTextIndexes?.Count > 1, context.Charge) != 3
                && (skipping == null || !skipping.Ignores(token, ref context.Operations))
                ? ApplyLookupAt(glyphs, index, feature.LookupIndex, feature.Value, context.CancellationToken, ref context.Operations, 0, skipping: skipping) : 0;
            index += Math.Max(1, advance);
        }
    }

    // A ligature relates the marks it skipped to its components by their order before the lookup.
    private static void NumberGlyphs(List<GlyphToken> glyphs, ref int operations) {
        ChargeOperations(ref operations, glyphs.Count);
        object identity = new object();
        for (int index = 0; index < glyphs.Count; index++) glyphs[index] = glyphs[index].WithLookupOrder(index, identity);
    }

    /// <summary>
    /// Finds the glyph <paramref name="offset"/> places from <paramref name="index"/> that the lookup does not ignore, or -1.
    /// The positions found so far are kept for the following offsets; without skipping they need no list.
    /// </summary>
    private static int GlyphAt(List<GlyphToken> glyphs, int index, int offset, int step, GlyphSkipping? skipping,
        ref List<int>? positions, ref int operations) {
        if (offset == 0) return index;
        if (skipping == null) {
            int position = index + offset * step;
            return (uint)position < (uint)glyphs.Count ? position : -1;
        }
        positions ??= new List<int> { index };
        while (positions.Count <= offset) {
            int next = positions[positions.Count - 1];
            if (next < 0) return -1;
            do { next += step; }
            while ((uint)next < (uint)glyphs.Count && skipping.Ignores(glyphs[next], ref operations));
            positions.Add((uint)next < (uint)glyphs.Count ? next : -1);
        }
        return positions[offset];
    }

    private static int[] InputPositions(List<GlyphToken> glyphs, int index, int count, GlyphSkipping? skipping,
        ref List<int>? positions, ref int operations) {
        ChargeOperations(ref operations, count);
        var result = new int[count];
        for (int input = 0; input < count; input++) result[input] = GlyphAt(glyphs, index, input, 1, skipping, ref positions, ref operations);
        return result;
    }

    /// <summary>The glyphs that one lookup steps over: those its flags ignore, and variation selectors.</summary>
    /// <remarks>
    /// A nested lookup uses its own flags for the other glyphs it reads. The glyph selected by its parent is not tested.
    /// </remarks>
    private sealed class GlyphSkipping {
        private readonly OfficeOpenTypeGlyphFilter _filter;
        private readonly ushort _flags;
        private readonly int _markSet;
        private readonly Action _charge;
        private int _inspections;

        internal GlyphSkipping(OfficeOpenTypeGlyphFilter filter, ushort flags, int markSet) {
            _filter = filter; _flags = flags; _markSet = markSet;
            _charge = () => _inspections++;
        }

        internal GlyphSkipping For(ushort flags, int markSet) =>
            flags == _flags && markSet == _markSet ? this : new GlyphSkipping(_filter, flags, markSet);

        internal bool Ignores(GlyphToken token, ref int operations) {
            _inspections = 0;
            bool ignored = OfficeTextElements.IsVariationSelector(token.Scalar) || _filter.IsIgnored(token, _flags, _markSet, _charge);
            ChargeOperations(ref operations, _inspections);
            return ignored;
        }

        internal bool IsMark(GlyphToken token, ref int operations) {
            _inspections = 0;
            int glyphClass = _filter.GetGlyphClass(token.GlyphId, token.Scalar, token.LigatureComponentTextIndexes?.Count > 1, _charge);
            ChargeOperations(ref operations, _inspections);
            return glyphClass == 3;
        }
    }
}
