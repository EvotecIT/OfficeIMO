namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubstitution {
    private const int MaximumContextGlyphs = 256;
    private const int MaximumContextLookupRecords = 256;
    private const int MaximumLookupRecursion = 8;
    private const int MaximumPreflightInspections = 100_000;

    internal bool CanApply(OfficeTextFeatureSettings settings, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(settings);
        cancellationToken.ThrowIfCancellationRequested();
        try {
            return CanApplyCore(settings, cancellationToken);
        } catch (Exception exception) when (exception is InvalidDataException
                                            || exception is OverflowException
                                            || exception is ArgumentOutOfRangeException
                                            || exception is IndexOutOfRangeException) {
            return false;
        }
    }

    private bool CanApplyCore(OfficeTextFeatureSettings settings, CancellationToken cancellationToken) {
        Ensure(_featureList, 2);
        int featureCount = _reader.ReadUInt16(_featureList);
        if (featureCount > MaximumFeatureRecords) return false;
        Ensure(_featureList + 2, checked(featureCount * 6));
        int inspections = 0;
        for (int featureIndex = 0; featureIndex < featureCount; featureIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            int record = _featureList + 2 + featureIndex * 6;
            string tag = ReadTag(record);
            if (!settings.TryGetValue(tag, out int setting) || setting <= 0) continue;
            int feature = Relative(_featureList, _reader.ReadUInt16(record + 4), 4);
            int lookupCount = _reader.ReadUInt16(feature + 2);
            if (lookupCount > MaximumLookupRecords) return false;
            Ensure(feature + 4, checked(lookupCount * 2));
            for (int index = 0; index < lookupCount; index++) {
                if (!CanApplyLookup(_reader.ReadUInt16(feature + 4 + index * 2), 0, ref inspections, cancellationToken)) return false;
            }
        }
        return true;
    }

    private bool CanApplyLookup(int lookupIndex, int depth, ref int inspections, CancellationToken cancellationToken, bool allowLigatures = true,
        LookupFilterUse? filters = null) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth >= MaximumLookupRecursion || ++inspections > MaximumPreflightInspections) return false;
        Ensure(_lookupList, 2);
        int lookupCount = _reader.ReadUInt16(_lookupList);
        if (lookupCount > MaximumLookupRecords || lookupIndex < 0 || lookupIndex >= lookupCount) return false;
        Ensure(_lookupList + 2, checked(lookupCount * 2));
        int lookup = Relative(_lookupList, _reader.ReadUInt16(_lookupList + 2 + lookupIndex * 2), 6);
        int lookupType = _reader.ReadUInt16(lookup);
        int lookupFlags = _reader.ReadUInt16(lookup + 2);
        if ((lookupFlags & 0xFF1E) != 0) {
            // Only a caller that applies the lookup with its own glyph skipping can accept it.
            if (filters == null) return false;
            filters.SkipsMarks |= (lookupFlags & 0xFF18) != 0;
            filters.SkipsBasesOrLigatures |= (lookupFlags & 0x0006) != 0;
        }
        if (lookupType < 1 || lookupType > 8) return false;
        int subtableCount = _reader.ReadUInt16(lookup + 4);
        if (subtableCount > MaximumSubtablesPerLookup) return false;
        Ensure(lookup + 6, checked(subtableCount * 2));
        if ((lookupFlags & 0x10) != 0) Ensure(lookup + 6 + subtableCount * 2, 2);
        for (int index = 0; index < subtableCount; index++) {
            if ((index & 63) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (++inspections > MaximumPreflightInspections) return false;
            int subtable = Relative(lookup, _reader.ReadUInt16(lookup + 6 + index * 2), 2);
            int effectiveType = lookupType;
            if (lookupType == 7) {
                Ensure(subtable, 8);
                if (_reader.ReadUInt16(subtable) != 1) return false;
                effectiveType = _reader.ReadUInt16(subtable + 2);
                uint relative = _reader.ReadUInt32(subtable + 4);
                if (relative > int.MaxValue) return false;
                subtable = Relative(subtable, (int)relative, 2);
            }
            if (effectiveType < 1 || effectiveType > 8 || effectiveType == 7) return false;
            int format = _reader.ReadUInt16(subtable);
            if (effectiveType == 1 && format != 1 && format != 2 ||
                effectiveType is 2 or 3 or 4 && format != 1) return false;
            if (effectiveType == 4) {
                if (!allowLigatures) return false;
                if (filters != null) filters.FormsLigatures = true;
            }
            if (effectiveType == 8 && (depth > 0 || subtableCount != 1)) return false;
            if ((effectiveType == 5 || effectiveType == 6) && format is < 1 or > 3) return false;
            if (effectiveType == 8 && _reader.ReadUInt16(subtable) != 1) return false;
            if ((effectiveType == 5 || effectiveType == 6)
                && !CanApplyContextLookupRecords(effectiveType, subtable, depth, ref inspections, cancellationToken, allowLigatures, filters)) return false;
        }
        return true;
    }

    /// <summary>Records which glyphs an accepted lookup or its nested lookups can skip, and whether they join glyphs.</summary>
    private sealed class LookupFilterUse {
        internal bool SkipsMarks { get; set; }
        internal bool SkipsBasesOrLigatures { get; set; }
        internal bool FormsLigatures { get; set; }
    }

    private bool CanApplyContextLookupRecords(int lookupType, int subtable, int depth, ref int inspections, CancellationToken cancellationToken,
        bool allowLigatures, LookupFilterUse? filters) {
        int counted = inspections;
        List<OfficeOpenTypeContextRules.Match> rules = ContextRules(() => {
            if (++counted > MaximumPreflightInspections) throw new InvalidDataException("GSUB preflight exceeded the managed inspection limit.");
        }).EnumerateRules(subtable, lookupType == 6);
        inspections = counted;
        foreach (OfficeOpenTypeContextRules.Match rule in rules) {
            if (rule.InputCount <= 0 || rule.RecordCount > MaximumContextLookupRecords) return false;
            Ensure(rule.Records, checked(rule.RecordCount * 4));
            for (int record = 0; record < rule.RecordCount; record++) {
                int nestedLookup = _reader.ReadUInt16(rule.Records + record * 4 + 2);
                if (!CanApplyLookup(nestedLookup, depth + 1, ref inspections, cancellationToken,
                    allowLigatures, filters)) return false;
            }
        }
        return true;
    }

    private OfficeOpenTypeContextRules ContextRules(Action charge) => new(
        offset => { Ensure(offset, 2); return _reader.ReadUInt16(offset); },
        (coverage, glyph) => { int operations = 0; return CoverageIndex(coverage, glyph, ref operations); },
        charge);

    private bool TryMatchContextRule(List<GlyphToken> glyphs, int index, int subtable, bool chained, GlyphSkipping? skipping,
        ref int operations, out OfficeOpenTypeContextRules.Match match, out int[] inputs) {
        int counted = operations;
        List<int>? following = null, preceding = null;
        int GlyphFollowing(int offset) {
            int position = GlyphAt(glyphs, index, offset, 1, skipping, ref following, ref counted);
            return position >= 0 ? glyphs[position].GlyphId : -1;
        }
        int GlyphPreceding(int offset) {
            int position = GlyphAt(glyphs, index, offset + 1, -1, skipping, ref preceding, ref counted);
            return position >= 0 ? glyphs[position].GlyphId : -1;
        }
        bool matched = ContextRules(() => ChargeOperations(ref counted, 1)).TryMatch(subtable, chained,
            GlyphFollowing, GlyphPreceding, (inputCount, offset) => GlyphFollowing(inputCount + offset), out match);
        operations = counted;
        inputs = Array.Empty<int>();
        if (!matched) return false;
        if (match.RecordCount > MaximumContextLookupRecords) throw new InvalidDataException("A GSUB context rule exceeds the managed lookup-record limit.");
        Ensure(match.Records, checked(match.RecordCount * 4));
        inputs = InputPositions(glyphs, index, match.InputCount, skipping, ref following, ref operations);
        return true;
    }

    private bool MatchesCoverages(List<GlyphToken> glyphs, int index, int first, int step, int subtable, int coverages, int count,
        GlyphSkipping? skipping, ref List<int>? positions, ref int operations) {
        for (int glyph = 0; glyph < count; glyph++) {
            int position = GlyphAt(glyphs, index, first + glyph, step, skipping, ref positions, ref operations);
            if (position < 0) return false;
            int coverage = Relative(subtable, _reader.ReadUInt16(coverages + glyph * 2), 4);
            if (CoverageIndex(coverage, glyphs[position].GlyphId, ref operations) < 0) return false;
        }
        return true;
    }

    private int ApplyMultiple(List<GlyphToken> glyphs, int index, int subtable, ContextSlots? slots, ref int operations) {
        Ensure(subtable, 6);
        if (_reader.ReadUInt16(subtable) != 1) return 0;
        int coverage = Relative(subtable, _reader.ReadUInt16(subtable + 2), 4);
        int coverageIndex = CoverageIndex(coverage, glyphs[index].GlyphId, ref operations);
        int sequenceCount = _reader.ReadUInt16(subtable + 4);
        if (sequenceCount > MaximumCoverageGlyphs || coverageIndex < 0 || coverageIndex >= sequenceCount) return 0;
        Ensure(subtable + 6, checked(sequenceCount * 2));
        int sequence = Relative(subtable, _reader.ReadUInt16(subtable + 6 + coverageIndex * 2), 2);
        int replacementCount = _reader.ReadUInt16(sequence);
        if (replacementCount <= 0 || replacementCount > MaximumContextGlyphs) return 0;
        Ensure(sequence + 2, checked(replacementCount * 2));
        if (glyphs.Count > MaximumGlyphs - replacementCount + 1)
            throw new InvalidDataException("GSUB shaping exceeded the managed glyph budget.");
        ChargeOperations(ref operations, replacementCount + (glyphs.Count - index) / MovedGlyphsPerOperation);
        GlyphToken source = glyphs[index];
        int first = _reader.ReadUInt16(sequence + 2);
        ValidateSelectedReplacement(first);
        glyphs[index] = source.WithGlyph(first);
        if (replacementCount == 1) return 1;
        var added = new GlyphToken[replacementCount - 1];
        for (int extra = 0; extra < added.Length; extra++) {
            int glyphId = _reader.ReadUInt16(sequence + 4 + extra * 2);
            ValidateSelectedReplacement(glyphId);
            added[extra] = new GlyphToken(glyphId, string.Empty, source.TextIndex, source.Scalar, isUnicodeContinuation: true, clusterStart: source.ClusterStart,
                    ligatureComponentTextIndexes: source.LigatureComponentTextIndexes, ligatureIdentity: source.LigatureIdentity,
                    ligatureComponent: source.LigatureComponent, lookupOrder: source.LookupOrder, lookupIdentity: source.LookupIdentity);
        }
        glyphs.InsertRange(index + 1, added);
        slots?.Replace(index, 1, replacementCount, ref operations);
        return replacementCount;
    }

    private int ApplyContextual(
        List<GlyphToken> glyphs,
        int index,
        int subtable,
        int featureValue,
        CancellationToken cancellationToken,
        ref int operations,
        int recursionDepth, ContextSlots? slots, GlyphSkipping? skipping) {
        Ensure(subtable, 6);
        int format = _reader.ReadUInt16(subtable);
        if (format is 1 or 2) return ApplyContextRule(glyphs, index, subtable, chained: false, featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
        if (format != 3) return 0;
        int glyphCount = _reader.ReadUInt16(subtable + 2);
        int recordCount = _reader.ReadUInt16(subtable + 4);
        if (glyphCount <= 0 || glyphCount > MaximumContextGlyphs || recordCount > MaximumContextLookupRecords) return 0;
        Ensure(subtable + 6, checked(glyphCount * 2 + recordCount * 4));
        List<int>? following = null;
        if (!MatchesCoverages(glyphs, index, 0, 1, subtable, subtable + 6, glyphCount, skipping, ref following, ref operations)) return 0;
        return ApplyLookupRecords(glyphs, InputPositions(glyphs, index, glyphCount, skipping, ref following, ref operations),
            subtable + 6 + glyphCount * 2, recordCount, featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
    }

    private int ApplyChainedContextual(
        List<GlyphToken> glyphs,
        int index,
        int subtable,
        int featureValue,
        CancellationToken cancellationToken,
        ref int operations,
        int recursionDepth, ContextSlots? slots, GlyphSkipping? skipping) {
        Ensure(subtable, 4);
        int format = _reader.ReadUInt16(subtable);
        if (format is 1 or 2) return ApplyContextRule(glyphs, index, subtable, chained: true, featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
        if (format != 3) return 0;
        int backtrackCoverages = subtable + 4;
        int backtrackCount = ReadBoundedCount(subtable + 2);
        int cursor = backtrackCoverages + backtrackCount * 2;
        int inputCount = ReadBoundedCount(cursor);
        int inputCoverages = cursor + 2;
        cursor = inputCoverages + inputCount * 2;
        int lookaheadCount = ReadBoundedCount(cursor);
        int lookaheadCoverages = cursor + 2;
        cursor = lookaheadCoverages + lookaheadCount * 2;
        List<int>? following = null, preceding = null;
        if (inputCount == 0
            || !MatchesCoverages(glyphs, index, 0, 1, subtable, inputCoverages, inputCount, skipping, ref following, ref operations)
            || !MatchesCoverages(glyphs, index, 1, -1, subtable, backtrackCoverages, backtrackCount, skipping, ref preceding, ref operations)
            || !MatchesCoverages(glyphs, index, inputCount, 1, subtable, lookaheadCoverages, lookaheadCount, skipping, ref following, ref operations)) return 0;
        int recordCount = _reader.ReadUInt16(cursor);
        cursor += 2;
        if (recordCount > MaximumContextLookupRecords) throw new InvalidDataException("A GSUB chained-context rule exceeds the managed lookup-record limit.");
        Ensure(cursor, checked(recordCount * 4));
        return ApplyLookupRecords(glyphs, InputPositions(glyphs, index, inputCount, skipping, ref following, ref operations), cursor, recordCount,
            featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
    }

    private int ApplyContextRule(List<GlyphToken> glyphs, int index, int subtable, bool chained, int featureValue,
        CancellationToken cancellationToken, ref int operations, int recursionDepth, ContextSlots? slots, GlyphSkipping? skipping) {
        if (!TryMatchContextRule(glyphs, index, subtable, chained, skipping, ref operations,
            out OfficeOpenTypeContextRules.Match match, out int[] inputs)) return 0;
        return ApplyLookupRecords(glyphs, inputs, match.Records, match.RecordCount,
            featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
    }

    private void ApplyReverseChaining(
        List<GlyphToken> glyphs,
        int subtable,
        CancellationToken cancellationToken,
        ref int operations, int sourceLimit, GlyphSkipping? skipping) {
        Ensure(subtable, 6);
        if (_reader.ReadUInt16(subtable) != 1) return;
        int coverage = Relative(subtable, _reader.ReadUInt16(subtable + 2), 4);
        int cursor = subtable + 4;
        int backtrackCount = ReadBoundedCount(cursor);
        cursor += 2;
        Ensure(cursor, checked(backtrackCount * 2 + 2));
        int backtrackCoverages = cursor;
        cursor += backtrackCount * 2;
        int lookaheadCount = ReadBoundedCount(cursor);
        cursor += 2;
        Ensure(cursor, checked(lookaheadCount * 2 + 2));
        int lookaheadCoverages = cursor;
        cursor += lookaheadCount * 2;
        int substituteCount = _reader.ReadUInt16(cursor);
        cursor += 2;
        if (substituteCount > MaximumCoverageGlyphs) throw new InvalidDataException("A GSUB reverse substitution exceeds the managed glyph limit.");
        Ensure(cursor, checked(substituteCount * 2));
        for (int index = glyphs.Count - 1; index >= 0; index--) {
            cancellationToken.ThrowIfCancellationRequested();
            if (++operations > MaxOperations) throw new InvalidDataException("GSUB shaping exceeded the managed operation budget.");
            if (glyphs[index].TextIndex >= sourceLimit) continue;
            int coverageIndex = CoverageIndex(coverage, glyphs[index].GlyphId, ref operations);
            if (coverageIndex < 0 || coverageIndex >= substituteCount || skipping != null && skipping.Ignores(glyphs[index], ref operations)) continue;
            List<int>? following = null, preceding = null;
            if (!MatchesCoverages(glyphs, index, 1, -1, subtable, backtrackCoverages, backtrackCount, skipping, ref preceding, ref operations)
                || !MatchesCoverages(glyphs, index, 1, 1, subtable, lookaheadCoverages, lookaheadCount, skipping, ref following, ref operations)) continue;
            int replacement = _reader.ReadUInt16(cursor + coverageIndex * 2);
            ValidateSelectedReplacement(replacement);
            glyphs[index] = glyphs[index].WithGlyph(replacement);
        }
    }

    private int ReadBoundedCount(int offset) {
        Ensure(offset, 2);
        int count = _reader.ReadUInt16(offset);
        if (count > MaximumContextGlyphs) throw new InvalidDataException("A GSUB context exceeds the managed glyph limit.");
        return count;
    }

    private int ApplyLookupRecords(
        List<GlyphToken> glyphs, int[] inputs, int records, int recordCount, int featureValue,
        CancellationToken cancellationToken, ref int operations, int recursionDepth, ContextSlots? enclosing, GlyphSkipping? skipping) {
        if (recursionDepth >= MaximumLookupRecursion) throw new InvalidDataException("GSUB contextual lookup recursion exceeded the managed limit.");
        var slots = new ContextSlots(inputs, enclosing);
        for (int record = 0; record < recordCount; record++) {
            cancellationToken.ThrowIfCancellationRequested();
            int sequenceIndex = _reader.ReadUInt16(records + record * 4);
            int lookupIndex = _reader.ReadUInt16(records + record * 4 + 2);
            // An earlier record can have shortened the sequence.
            if (sequenceIndex < slots.Count)
                ApplyLookupAt(glyphs, slots[sequenceIndex], lookupIndex, featureValue, cancellationToken, ref operations, recursionDepth + 1, slots, skipping);
        }
        return Math.Max(1, slots.End - inputs[0]);
    }

    // Records run in order, and each one indexes the sequence that the previous records left:
    // glyphs from a multiple substitution join it, and glyphs consumed by a ligature leave it.
    // Keep the enclosing matches aligned as well.
    private sealed class ContextSlots {
        private readonly List<int> _positions;
        private readonly ContextSlots? _enclosing;

        internal ContextSlots(int[] positions, ContextSlots? enclosing) {
            _positions = new List<int>(positions);
            End = positions[positions.Length - 1] + 1;
            _enclosing = enclosing;
        }

        internal int this[int index] => _positions[index];
        internal int Count => _positions.Count;
        internal int End { get; private set; }

        internal void Replace(int start, int removed, int added, ref int operations) {
            if (removed == added) return;
            int end = start + removed;
            int delta = added - removed;
            for (ContextSlots? match = this; match != null; match = match._enclosing) {
                ChargeOperations(ref operations, match._positions.Count + added);
                List<int> positions = match._positions;
                int slot = 0, selected = -1;
                for (int source = 0; source < positions.Count; source++) {
                    int position = positions[source];
                    if (position > start && position < end || position == start && added == 0) continue;
                    if (position == start) selected = slot;
                    positions[slot++] = position >= end ? position + delta : position;
                }
                positions.RemoveRange(slot, positions.Count - slot);
                if (selected >= 0)
                    for (int extra = 1; extra < added; extra++) positions.Insert(selected + extra, start + extra);
                if (match.End >= end) match.End += delta;
                else if (match.End > start) match.End = start + added;
            }
        }
    }

    private int ApplyLookupAt(
        List<GlyphToken> glyphs,
        int glyphIndex,
        int lookupIndex,
        int featureValue,
        CancellationToken cancellationToken,
        ref int operations,
        int recursionDepth, ContextSlots? slots = null, GlyphSkipping? skipping = null) {
        Ensure(_lookupList, 2);
        int lookupCount = _reader.ReadUInt16(_lookupList);
        if (lookupIndex < 0 || lookupIndex >= lookupCount || glyphIndex < 0 || glyphIndex >= glyphs.Count) return 0;
        if (lookupCount > MaximumLookupRecords) throw new InvalidDataException("A GSUB lookup list exceeds the managed lookup limit.");
        Ensure(_lookupList + 2, checked(lookupCount * 2));
        int lookup = Relative(_lookupList, _reader.ReadUInt16(_lookupList + 2 + lookupIndex * 2), 6);
        int lookupType = _reader.ReadUInt16(lookup);
        int subtableCount = _reader.ReadUInt16(lookup + 4);
        if (subtableCount > MaximumSubtablesPerLookup) throw new InvalidDataException("A GSUB lookup exceeds the managed subtable limit.");
        Ensure(lookup + 6, checked(subtableCount * 2));
        if (recursionDepth > 0 && skipping != null) {
            ushort flags = _reader.ReadUInt16(lookup + 2);
            skipping = skipping.For(flags, ReadMarkFilteringSet(lookup, subtableCount, flags));
        }
        return ApplyLookupSubtables(glyphs, glyphIndex, lookup, lookupType, subtableCount, featureValue, cancellationToken,
            ref operations, recursionDepth, slots, skipping);
    }

    private int ApplyLookupSubtables(List<GlyphToken> glyphs, int glyphIndex, int lookup, int lookupType, int subtableCount,
        int featureValue, CancellationToken cancellationToken, ref int operations, int recursionDepth, ContextSlots? slots, GlyphSkipping? skipping) {
        for (int subtableIndex = 0; subtableIndex < subtableCount; subtableIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (++operations > MaxOperations) throw new InvalidDataException("GSUB shaping exceeded the managed operation budget.");
            int subtable = Relative(lookup, _reader.ReadUInt16(lookup + 6 + subtableIndex * 2), 2);
            if (lookupType == 7) {
                Ensure(subtable, 8);
                if (_reader.ReadUInt16(subtable) != 1) continue;
                int extendedType = _reader.ReadUInt16(subtable + 2);
                uint relative = _reader.ReadUInt32(subtable + 4);
                if (relative > int.MaxValue) continue;
                int advance = ApplySubtableAt(glyphs, glyphIndex, extendedType, Relative(subtable, (int)relative, 2), featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
                if (advance > 0) return advance;
            } else {
                int advance = ApplySubtableAt(glyphs, glyphIndex, lookupType, subtable, featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
                if (advance > 0) return advance;
            }
        }
        return 0;
    }

    private int ApplySubtableAt(
        List<GlyphToken> glyphs, int index, int lookupType, int subtable, int featureValue,
        CancellationToken cancellationToken, ref int operations, int recursionDepth, ContextSlots? slots, GlyphSkipping? skipping) {
        if (index < 0 || index >= glyphs.Count) return 0;
        if (lookupType == 1) return ApplySingle(glyphs, index, subtable, ref operations) ? 1 : 0;
        if (lookupType == 2) return ApplyMultiple(glyphs, index, subtable, slots, ref operations);
        if (lookupType == 3) return ApplyAlternate(glyphs, index, subtable, featureValue, ref operations) ? 1 : 0;
        if (lookupType == 4) return ApplyLigature(glyphs, index, subtable, slots, skipping, ref operations) ? 1 : 0;
        if (lookupType == 5) return ApplyContextual(glyphs, index, subtable, featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
        if (lookupType == 6) return ApplyChainedContextual(glyphs, index, subtable, featureValue, cancellationToken, ref operations, recursionDepth, slots, skipping);
        return 0;
    }
}
