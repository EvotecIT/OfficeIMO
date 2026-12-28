namespace OfficeIMO.Drawing;

/// <summary>Bounded GSUB single, alternate, ligature, and extension lookup interpreter.</summary>
internal sealed partial class OfficeOpenTypeSubstitution {
    private const int MaximumFeatureRecords = 4096;
    private const int MaximumLookupRecords = 4096;
    private const int MaximumSubtablesPerLookup = 256;
    private const int MaximumCoverageGlyphs = 65535;
    // Fonts with many contextual rules, such as Naskh book faces, need several hundred steps for each character.
    private const int MaxOperations = 4_000_000;
    private const int MaximumGlyphs = 1_000_000;
    // Inserting or removing a glyph moves the following ones as one block copy.
    private const int MovedGlyphsPerOperation = 16;

    private readonly OfficeOpenTypeReader _reader;
    private readonly int _table;
    private readonly int _end;
    private readonly int _featureList;
    private readonly int _lookupList;
    private readonly Lazy<(int[]? Indexes, int Required)> _latinDefaultFeatures;
    private LatinDefaultLookupCache? _latinDefaultLookups;
    private LatinDefaultLookupCache? _latinExplicitLookups;
    private readonly Lazy<OfficeOpenTypeGlyphFilter?> _glyphFilter;

    private OfficeOpenTypeSubstitution(OfficeOpenTypeReader reader, int table, int length) {
        _reader = reader;
        _table = table;
        _end = checked(table + length);
        Ensure(table, 10);
        _featureList = Relative(table, reader.ReadUInt16(table + 6), 2);
        _lookupList = Relative(table, reader.ReadUInt16(table + 8), 2);
        _latinDefaultFeatures = new Lazy<(int[]? Indexes, int Required)>(() => {
            int[]? indexes = ReadLatinDefaultFeatureIndexes(out int required);
            return (indexes, required);
        });
        _glyphFilter = new Lazy<OfficeOpenTypeGlyphFilter?>(() => OfficeOpenTypeGlyphFilter.TryCreate(reader.Data));
    }

    private sealed class LatinDefaultLookupCache {
        internal LatinDefaultLookupCache(OfficeTextFeatureSettings settings, LatinDefaultLookup[]? lookups, bool filtersMarks) {
            Settings = settings; Lookups = lookups; FiltersMarks = filtersMarks;
        }
        internal OfficeTextFeatureSettings Settings { get; }
        internal LatinDefaultLookup[]? Lookups { get; }
        /// <summary>Whether a selected lookup skips marks, so runs containing a mark must decline.</summary>
        internal bool FiltersMarks { get; }
    }

    /// <summary>One selected lookup, its feature value and whether it skips base glyphs or ligatures.</summary>
    private readonly record struct LatinDefaultLookup(int Index, int Value, bool Filtered);

    internal static OfficeOpenTypeSubstitution? TryCreate(byte[] data) {
        try {
            OfficeOpenTypeReader? reader = OfficeOpenTypeReader.TryCreate(data);
            if (reader == null || !reader.TryGetTable("GSUB", out int table, out int length) || length < 10) return null;
            return new OfficeOpenTypeSubstitution(reader, table, length);
        } catch (Exception exception) when (exception is InvalidDataException
                                            || exception is OverflowException
                                            || exception is ArgumentOutOfRangeException
                                            || exception is IndexOutOfRangeException) {
            return null;
        }
    }

    internal void Apply(List<GlyphToken> glyphs, OfficeTextFeatureSettings settings, System.Threading.CancellationToken cancellationToken) {
        if (glyphs.Count == 0 || settings.IsDefault) return;
        Ensure(_featureList, 2);
        int featureCount = _reader.ReadUInt16(_featureList);
        if (featureCount > MaximumFeatureRecords) throw new InvalidDataException("The GSUB feature list exceeds the managed shaping limit.");
        Ensure(_featureList + 2, checked(featureCount * 6));
        int operations = 0;
        for (int featureIndex = 0; featureIndex < featureCount; featureIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            int record = _featureList + 2 + featureIndex * 6;
            string tag = ReadTag(record);
            if (!settings.TryGetValue(tag, out int setting) || setting <= 0) continue;
            int feature = Relative(_featureList, _reader.ReadUInt16(record + 4), 4);
            Ensure(feature, 4);
            int lookupCount = _reader.ReadUInt16(feature + 2);
            if (lookupCount > MaximumLookupRecords) throw new InvalidDataException("The GSUB feature lookup list exceeds the managed shaping limit.");
            Ensure(feature + 4, checked(lookupCount * 2));
            for (int lookupIndex = 0; lookupIndex < lookupCount; lookupIndex++) {
                ApplyLookup(
                    glyphs,
                    _reader.ReadUInt16(feature + 4 + lookupIndex * 2),
                    setting,
                    cancellationToken,
                    ref operations);
            }
        }
    }

    private void ApplyLookup(
        List<GlyphToken> glyphs,
        int lookupIndex,
        int featureValue,
        System.Threading.CancellationToken cancellationToken,
        ref int operations, GlyphSkipping? skipping = null, int sourceLimit = int.MaxValue) {
        Ensure(_lookupList, 2);
        int lookupCount = _reader.ReadUInt16(_lookupList);
        if (lookupCount > MaximumLookupRecords || lookupIndex < 0 || lookupIndex >= lookupCount) return;
        Ensure(_lookupList + 2, checked(lookupCount * 2));
        int lookup = Relative(_lookupList, _reader.ReadUInt16(_lookupList + 2 + lookupIndex * 2), 6);
        int lookupType = _reader.ReadUInt16(lookup);
        int subtableCount = _reader.ReadUInt16(lookup + 4);
        if (subtableCount > MaximumSubtablesPerLookup) throw new InvalidDataException("A GSUB lookup exceeds the managed subtable limit.");
        Ensure(lookup + 6, checked(subtableCount * 2));
        if (subtableCount == 0) return;
        int firstSubtable = Relative(lookup, _reader.ReadUInt16(lookup + 6), 2);
        int effectiveType = lookupType;
        if (lookupType == 7) {
            Ensure(firstSubtable, 8);
            effectiveType = _reader.ReadUInt16(firstSubtable + 2);
            uint relative = _reader.ReadUInt32(firstSubtable + 4);
            if (relative > int.MaxValue) throw new InvalidDataException("A GSUB extension offset exceeds the managed limit.");
            firstSubtable = Relative(firstSubtable, (int)relative, 2);
        }
        if (effectiveType == 8) {
            ApplyReverseChaining(glyphs, firstSubtable, cancellationToken, ref operations, sourceLimit, skipping);
            return;
        }
        for (int glyphIndex = 0; glyphIndex < glyphs.Count;) {
            cancellationToken.ThrowIfCancellationRequested();
            int advance = glyphs[glyphIndex].TextIndex < sourceLimit
                && (skipping == null || !skipping.Ignores(glyphs[glyphIndex], ref operations))
                ? ApplyLookupAt(glyphs, glyphIndex, lookupIndex, featureValue, cancellationToken, ref operations, 0, skipping: skipping) : 0;
            glyphIndex += Math.Max(1, advance);
        }
    }

    private bool ApplySingle(List<GlyphToken> glyphs, int index, int subtable, ref int operations) {
        Ensure(subtable, 6);
        int format = _reader.ReadUInt16(subtable);
        int coverage = Relative(subtable, _reader.ReadUInt16(subtable + 2), 4);
        int coverageIndex = CoverageIndex(coverage, glyphs[index].GlyphId, ref operations);
        if (coverageIndex < 0) return false;
        int replacement;
        if (format == 1) {
            replacement = unchecked((ushort)(glyphs[index].GlyphId + _reader.ReadInt16(subtable + 4)));
        } else if (format == 2) {
            int glyphCount = _reader.ReadUInt16(subtable + 4);
            if (glyphCount > MaximumCoverageGlyphs || coverageIndex >= glyphCount) return false;
            Ensure(subtable + 6, checked(glyphCount * 2));
            replacement = _reader.ReadUInt16(subtable + 6 + coverageIndex * 2);
        } else {
            return false;
        }
        ValidateSelectedReplacement(replacement);
        glyphs[index] = glyphs[index].WithGlyph(replacement);
        return true;
    }

    private bool ApplyAlternate(List<GlyphToken> glyphs, int index, int subtable, int featureValue, ref int operations) {
        Ensure(subtable, 6);
        if (_reader.ReadUInt16(subtable) != 1) return false;
        int coverage = Relative(subtable, _reader.ReadUInt16(subtable + 2), 4);
        int coverageIndex = CoverageIndex(coverage, glyphs[index].GlyphId, ref operations);
        int setCount = _reader.ReadUInt16(subtable + 4);
        if (setCount > MaximumCoverageGlyphs || coverageIndex < 0 || coverageIndex >= setCount) return false;
        Ensure(subtable + 6, checked(setCount * 2));
        int set = Relative(subtable, _reader.ReadUInt16(subtable + 6 + coverageIndex * 2), 2);
        int alternateCount = _reader.ReadUInt16(set);
        if (alternateCount <= 0 || alternateCount > MaximumCoverageGlyphs) return false;
        Ensure(set + 2, checked(alternateCount * 2));
        int selected = Math.Min(Math.Max(1, featureValue), alternateCount) - 1;
        int replacement = _reader.ReadUInt16(set + 2 + selected * 2);
        ValidateSelectedReplacement(replacement);
        glyphs[index] = glyphs[index].WithGlyph(replacement);
        return true;
    }

    private void ValidateSelectedReplacement(int glyphId) {
        if (glyphId <= 0 || glyphId >= _reader.GlyphCount)
            throw new InvalidDataException("A selected GSUB replacement lies outside the usable glyph range.");
    }

    private bool ApplyLigature(List<GlyphToken> glyphs, int index, int subtable, ContextSlots? slots, GlyphSkipping? skipping, ref int operations) {
        Ensure(subtable, 6);
        if (_reader.ReadUInt16(subtable) != 1) return false;
        int coverage = Relative(subtable, _reader.ReadUInt16(subtable + 2), 4);
        int coverageIndex = CoverageIndex(coverage, glyphs[index].GlyphId, ref operations);
        int setCount = _reader.ReadUInt16(subtable + 4);
        if (setCount > MaximumCoverageGlyphs || coverageIndex < 0 || coverageIndex >= setCount) return false;
        Ensure(subtable + 6, checked(setCount * 2));
        int set = Relative(subtable, _reader.ReadUInt16(subtable + 6 + coverageIndex * 2), 2);
        int ligatureCount = _reader.ReadUInt16(set);
        if (ligatureCount > MaximumCoverageGlyphs) return false;
        Ensure(set + 2, checked(ligatureCount * 2));
        int bestLigature = 0;
        int bestComponentCount = 0;
        List<int>? matched = null;
        for (int ligatureIndex = 0; ligatureIndex < ligatureCount; ligatureIndex++) {
            ChargeOperations(ref operations, 1);
            int ligature = Relative(set, _reader.ReadUInt16(set + 2 + ligatureIndex * 2), 4);
            int replacement = _reader.ReadUInt16(ligature);
            int componentCount = _reader.ReadUInt16(ligature + 2);
            // A ligature of one component is a plain replacement, as Khmer UI uses for its split vowels.
            if (componentCount < 1 || componentCount > glyphs.Count - index) continue;
            Ensure(ligature + 4, checked((componentCount - 1) * 2));
            bool matches = true;
            for (int component = 1; component < componentCount; component++) {
                ChargeOperations(ref operations, 1);
                int position = GlyphAt(glyphs, index, component, 1, skipping, ref matched, ref operations);
                if (position < 0 || glyphs[position].GlyphId != _reader.ReadUInt16(ligature + 4 + (component - 1) * 2)) {
                    matches = false;
                    break;
                }
            }
            if (matches) {
                ValidateSelectedReplacement(replacement);
                bestLigature = replacement;
                bestComponentCount = componentCount;
                // LigatureSet order is the font's preference order.
                break;
            }
        }
        if (bestComponentCount == 0) return false;
        int[] components = InputPositions(glyphs, index, bestComponentCount, skipping, ref matched, ref operations);
        int unicodeLength = 0;
        for (int component = 0; component < bestComponentCount; component++) {
            int length = glyphs[components[component]].UnicodeText.Length;
            ChargeOperations(ref operations, length);
            unicodeLength += length;
        }
        var unicodeBuilder = new System.Text.StringBuilder(unicodeLength);
        for (int component = 0; component < bestComponentCount; component++) unicodeBuilder.Append(glyphs[components[component]].UnicodeText);
        GlyphToken first = glyphs[index];
        GlyphToken source = first;
        int clusterStart = first.ClusterStart;
        List<int>? componentStarts = skipping == null ? null : new List<int>();
        for (int component = 0; componentStarts == null && component < bestComponentCount; component++) {
            GlyphToken token = glyphs[components[component]];
            if (token.LigatureComponentTextIndexes != null || OfficeTextElements.IsJoiningScriptScalar(token.Scalar)
                || OfficeTextElements.ContainsCombiningMark(token.UnicodeText)) { componentStarts = new List<int>(); break; }
        }
        for (int component = 0; component < bestComponentCount; component++) {
            GlyphToken token = glyphs[components[component]];
            clusterStart = Math.Min(clusterStart, token.ClusterStart);
            if (source.UnicodeText.Length == 0 && token.UnicodeText.Length > 0) source = token;
        }
        // A ligature that starts at a control, such as ZWJ joined to the next emoji of a
        // family sequence, paints that emoji: it takes the first visible component's scalar.
        int scalar = source.Scalar;
        for (int component = 0; component < bestComponentCount && OfficeManagedTextShaper.IsNonPaintingControl(scalar); component++) {
            int candidate = glyphs[components[component]].Scalar;
            if (!OfficeManagedTextShaper.IsNonPaintingControl(candidate)) scalar = candidate;
        }
        // Ordinary Latin ligatures keep their allocation profile. Explicit association
        // is needed only for script/mark-aware multi-base constructions.
        object? association = componentStarts == null ? first.LigatureIdentity
            : ClassifyLigatureInputs(glyphs, components, componentStarts, ref operations);
        glyphs[index] = new GlyphToken(bestLigature, unicodeBuilder.ToString(), source.TextIndex, scalar,
            isUnicodeContinuation: unicodeLength == 0, clusterStart: clusterStart,
            ligatureComponentTextIndexes: componentStarts?.ToArray(), ligatureIdentity: association,
            ligatureComponent: association != null && !ReferenceEquals(association, first.LigatureIdentity) ? 0 : first.LigatureComponent,
            lookupOrder: first.LookupOrder, lookupIdentity: first.LookupIdentity);
        if (skipping == null) RemapUnfilteredLigatureMarks(glyphs, index, bestComponentCount, ref operations);
        else AssociateSkippedMarks(glyphs, components, skipping, ref operations);
        if (components[bestComponentCount - 1] == index + bestComponentCount - 1) {
            glyphs.RemoveRange(index + 1, bestComponentCount - 1);
            slots?.Replace(index, bestComponentCount, 1, ref operations);
            return true;
        }
        for (int component = bestComponentCount - 1; component > 0; component--) {
            ChargeOperations(ref operations, 1 + (glyphs.Count - components[component]) / MovedGlyphsPerOperation);
            glyphs.RemoveAt(components[component]);
            slots?.Replace(components[component], 1, 0, ref operations);
        }
        return true;
    }

    private static void ChargeOperations(ref int operations, int count) {
        if (count < 0 || count > MaxOperations - operations) {
            throw new InvalidDataException("GSUB shaping exceeded the managed operation budget.");
        }
        operations += count;
    }

    private int CoverageIndex(int coverage, int glyphId, ref int operations) {
        Ensure(coverage, 4);
        int format = _reader.ReadUInt16(coverage);
        int count = _reader.ReadUInt16(coverage + 2);
        if (count > MaximumCoverageGlyphs) throw new InvalidDataException("A GSUB coverage table exceeds the managed glyph limit.");
        if (format == 1) {
            Ensure(coverage + 4, checked(count * 2));
            int low = 0;
            int high = count - 1;
            while (low <= high) {
                ChargeOperations(ref operations, 1);
                int middle = low + (high - low) / 2;
                int candidate = _reader.ReadUInt16(coverage + 4 + middle * 2);
                if (glyphId < candidate) high = middle - 1;
                else if (glyphId > candidate) low = middle + 1;
                else return middle;
            }
            return -1;
        }
        if (format == 2) {
            Ensure(coverage + 4, checked(count * 6));
            // Ranges are ordered by glyph ID, as the individual glyphs of format 1 are.
            int low = 0;
            int high = count - 1;
            while (low <= high) {
                ChargeOperations(ref operations, 1);
                int middle = low + (high - low) / 2;
                int range = coverage + 4 + middle * 6;
                int start = _reader.ReadUInt16(range);
                if (glyphId < start) high = middle - 1;
                else if (glyphId > _reader.ReadUInt16(range + 2)) low = middle + 1;
                else return checked(_reader.ReadUInt16(range + 4) + glyphId - start);
            }
        }
        return -1;
    }

    private int Relative(int origin, int relative, int minimumLength) {
        int offset = checked(origin + relative);
        Ensure(offset, minimumLength);
        return offset;
    }

    private void Ensure(int offset, int length) {
        if (offset < _table || length < 0 || offset > _end - length) throw new InvalidDataException("The GSUB table is truncated.");
        _reader.EnsureAvailable(offset, length);
    }

    private string ReadTag(int offset) {
        Ensure(offset, 4);
        return OfficeOpenTypeTags.ToTag(_reader.ReadUInt32(offset));
    }

    internal readonly struct GlyphToken {
        // Ordinary tokens keep the original single reference to component starts.
        // Script-aware runs use that same slot for optional immutable metadata,
        // preserving the token's size and the default Latin allocation path.
        private readonly object? _componentData;

        internal GlyphToken(int glyphId, string unicodeText, int textIndex, int scalar, bool isUnicodeContinuation = false, int? clusterStart = null,
            IReadOnlyList<int>? ligatureComponentTextIndexes = null, object? ligatureIdentity = null,
            int ligatureComponent = 0, int lookupOrder = -1, object? lookupIdentity = null)
            : this(glyphId, unicodeText, textIndex, scalar, isUnicodeContinuation, clusterStart ?? textIndex,
                ligatureIdentity != null || ligatureComponent != 0 || lookupOrder >= 0 || lookupIdentity != null
                    ? new GlyphAssociationData(ligatureComponentTextIndexes, ligatureIdentity, ligatureComponent,
                        lookupOrder, lookupIdentity) : ligatureComponentTextIndexes) {
        }

        private GlyphToken(int glyphId, string unicodeText, int textIndex, int scalar, bool isUnicodeContinuation,
            int clusterStart, object? componentData) {
            GlyphId = glyphId;
            UnicodeText = unicodeText;
            TextIndex = textIndex;
            Scalar = scalar;
            IsUnicodeContinuation = isUnicodeContinuation;
            ClusterStart = clusterStart;
            _componentData = componentData;
        }

        internal int GlyphId { get; }
        internal string UnicodeText { get; }
        internal int TextIndex { get; }
        internal int Scalar { get; }
        internal bool IsUnicodeContinuation { get; }
        internal int ClusterStart { get; }
        /// <summary>Logical starts of a ligature's non-mark components, used by GPOS mark attachment.</summary>
        internal IReadOnlyList<int>? LigatureComponentTextIndexes => _componentData is GlyphAssociationData metadata
            ? metadata.ComponentStarts : (IReadOnlyList<int>?)_componentData;
        /// <summary>Operation-local GSUB association; unrelated ligatures never compare equal.</summary>
        internal object? LigatureIdentity => (_componentData as GlyphAssociationData)?.Identity;
        /// <summary>One-based component for a retained mark; zero means no component association.</summary>
        internal int LigatureComponent => (_componentData as GlyphAssociationData)?.Component ?? 0;
        internal int LookupOrder => (_componentData as GlyphAssociationData)?.LookupOrder ?? -1;
        internal object? LookupIdentity => (_componentData as GlyphAssociationData)?.LookupIdentity;
        internal GlyphToken WithGlyph(int glyphId) => new GlyphToken(glyphId, UnicodeText, TextIndex, Scalar, IsUnicodeContinuation, ClusterStart,
            _componentData);
        internal GlyphToken WithSource(string text, bool continuation) => new GlyphToken(GlyphId, text, TextIndex, Scalar,
            continuation, ClusterStart, _componentData);
        internal GlyphToken WithClusterStart(int clusterStart) => new GlyphToken(GlyphId, UnicodeText, TextIndex, Scalar,
            IsUnicodeContinuation, clusterStart, _componentData);
        internal GlyphToken WithLigatureAttachment(GlyphToken ligature, int component) => new GlyphToken(
            GlyphId, UnicodeText, TextIndex, Scalar, IsUnicodeContinuation, ligature.ClusterStart,
            LigatureComponentTextIndexes, ligature.LigatureIdentity, component, LookupOrder, LookupIdentity);
        internal GlyphToken WithLookupOrder(int order, object identity) => new GlyphToken(GlyphId, UnicodeText, TextIndex,
            Scalar, IsUnicodeContinuation, ClusterStart, LigatureComponentTextIndexes, LigatureIdentity, LigatureComponent,
            order, identity);

        private sealed class GlyphAssociationData {
            internal GlyphAssociationData(IReadOnlyList<int>? starts, object? identity, int component,
                int lookupOrder, object? lookupIdentity) {
                ComponentStarts = starts; Identity = identity; Component = component;
                LookupOrder = lookupOrder; LookupIdentity = lookupIdentity;
            }
            internal IReadOnlyList<int>? ComponentStarts { get; }
            internal object? Identity { get; }
            internal int Component { get; }
            internal int LookupOrder { get; }
            internal object? LookupIdentity { get; }
        }
    }
}
