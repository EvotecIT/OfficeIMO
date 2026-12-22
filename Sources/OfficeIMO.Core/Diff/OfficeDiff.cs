namespace OfficeIMO.Diff;

/// <summary>
/// Computes edit scripts between sequences: generic items with a comparer, or text split into lines, words or characters.
/// </summary>
/// <remarks>
/// Items are interned to integer ids first, so the comparer is called once per item rather than once per comparison.
/// Every result is complete: when a work or time limit stops the alignment, the remaining regions are reported as
/// whole deletions and insertions and <see cref="OfficeDiffResult{T}.LimitReached"/> is set.
/// </remarks>
public static class OfficeDiff {
    /// <summary>Compares two sequences.</summary>
    /// <param name="oldItems">Old sequence.</param>
    /// <param name="newItems">New sequence.</param>
    /// <param name="comparer">Item comparer. Defaults to <see cref="EqualityComparer{T}.Default"/>.</param>
    /// <param name="options">Diff settings.</param>
    /// <param name="cancellationToken">Cancels the alignment.</param>
    public static OfficeDiffResult<T> Compare<T>(IReadOnlyList<T> oldItems, IReadOnlyList<T> newItems, IEqualityComparer<T>? comparer = null,
        OfficeDiffOptions? options = null, CancellationToken cancellationToken = default) =>
        Compare(oldItems, newItems, comparer, options, weight: null, isSeparator: null, cancellationToken);

    /// <summary>Compares two texts line by line. Line terminators are part of each line.</summary>
    public static OfficeDiffResult<OfficeDiffToken> CompareLines(string? oldText, string? newText, OfficeDiffOptions? options = null, CancellationToken cancellationToken = default) =>
        CompareTokens(OfficeTextTokenizer.Lines(oldText), OfficeTextTokenizer.Lines(newText), OfficeTextTokenComparer.ForLines(options), options, cancellationToken);

    /// <summary>Compares two texts word by word (see <see cref="OfficeTextTokenizer.Words"/>).</summary>
    public static OfficeDiffResult<OfficeDiffToken> CompareWords(string? oldText, string? newText, OfficeDiffOptions? options = null, CancellationToken cancellationToken = default) =>
        CompareTokens(OfficeTextTokenizer.Words(oldText), OfficeTextTokenizer.Words(newText), OfficeTextTokenComparer.ForWords(options), options, cancellationToken);

    /// <summary>Compares two texts by user-perceived character (grapheme cluster).</summary>
    public static OfficeDiffResult<OfficeDiffToken> CompareCharacters(string? oldText, string? newText, OfficeDiffOptions? options = null, CancellationToken cancellationToken = default) =>
        CompareTokens(OfficeTextTokenizer.Characters(oldText), OfficeTextTokenizer.Characters(newText), OfficeTextTokenComparer.ForCharacters(options), options, cancellationToken);

    /// <summary>Compares two token sequences produced by <see cref="OfficeTextTokenizer"/> or by a caller, honouring the text settings in <paramref name="options"/>.</summary>
    public static OfficeDiffResult<OfficeDiffToken> CompareTokens(IReadOnlyList<OfficeDiffToken> oldTokens, IReadOnlyList<OfficeDiffToken> newTokens,
        OfficeDiffOptions? options = null, CancellationToken cancellationToken = default) =>
        CompareTokens(oldTokens, newTokens, OfficeTextTokenComparer.ForWords(options), options, cancellationToken);

    private static OfficeDiffResult<OfficeDiffToken> CompareTokens(IReadOnlyList<OfficeDiffToken> oldTokens, IReadOnlyList<OfficeDiffToken> newTokens,
        OfficeTextTokenComparer comparer, OfficeDiffOptions? options, CancellationToken cancellationToken) =>
        Compare(oldTokens, newTokens, comparer, options, static token => Math.Max(1, token.Length), static token => token.Kind == OfficeTextTokenKind.Whitespace || string.IsNullOrWhiteSpace(token.Text), cancellationToken);

    internal static OfficeDiffResult<T> Compare<T>(IReadOnlyList<T> oldItems, IReadOnlyList<T> newItems, IEqualityComparer<T>? comparer,
        OfficeDiffOptions? options, Func<T, int>? weight, Func<T, bool>? isSeparator, CancellationToken cancellationToken) {
        if (oldItems is null) throw new ArgumentNullException(nameof(oldItems));
        if (newItems is null) throw new ArgumentNullException(nameof(newItems));
        comparer ??= EqualityComparer<T>.Default;
        options ??= new OfficeDiffOptions();

        int[] oldIds = new int[oldItems.Count];
        int[] newIds = new int[newItems.Count];
        Intern(oldItems, newItems, comparer, oldIds, newIds, cancellationToken);
        bool[]? oldSeparators = isSeparator is null ? null : Flags(oldItems, isSeparator);
        bool[]? newSeparators = isSeparator is null ? null : Flags(newItems, isSeparator);
        OfficeDiffEngine engine;
        IReadOnlyList<OfficeDiffMatch> matches;
        if (options.SemanticCleanup && oldSeparators != null && newSeparators != null) {
            // Every pair of words has a space between them, so counting spaces can line up unrelated sentences
            // instead of the one both sides share. The words decide, and the separators around them follow.
            int[] oldWords = Unflagged(oldSeparators);
            int[] newWords = Unflagged(newSeparators);
            engine = OfficeDiffEngine.Run(Pick(oldIds, oldWords), Pick(newIds, newWords), options, cancellationToken);
            matches = WithSeparators(engine.Matches, oldWords, newWords, oldIds, newIds, oldSeparators, newSeparators);
        } else {
            engine = OfficeDiffEngine.Run(oldIds, newIds, options, cancellationToken);
            matches = engine.Matches;
        }

        if (oldSeparators != null && newSeparators != null && matches.Count > 1) {
            matches = OfficeDiffBoundaries.Align(matches, oldIds, newIds, oldSeparators, newSeparators);
        }

        if (options.SemanticCleanup && matches.Count > 0) {
            Func<T, int> measure = weight ?? (static _ => 1);
            matches = CleanupSemantic(matches, oldItems, newItems, measure);
        }

        IReadOnlyList<OfficeDiffEdit> edits = BuildEdits(matches, oldItems.Count, newItems.Count);
        return new OfficeDiffResult<T>(oldItems, newItems, edits, comparer, options.Algorithm, engine.LimitReached, engine.WorkUnits);
    }

    private static bool[] Flags<T>(IReadOnlyList<T> items, Func<T, bool> predicate) {
        bool[] flags = new bool[items.Count];
        for (int index = 0; index < items.Count; index++) flags[index] = predicate(items[index]);
        return flags;
    }

    private static int[] Unflagged(bool[] flags) {
        var indices = new List<int>(flags.Length);
        for (int index = 0; index < flags.Length; index++) {
            if (!flags[index]) indices.Add(index);
        }

        return indices.ToArray();
    }

    private static int[] Pick(int[] values, int[] indices) {
        int[] picked = new int[indices.Length];
        for (int index = 0; index < indices.Length; index++) picked[index] = values[indices[index]];
        return picked;
    }

    // Turns matches between words into matches between all items: equal separators next to a matched word match too.
    private static IReadOnlyList<OfficeDiffMatch> WithSeparators(IReadOnlyList<OfficeDiffMatch> wordMatches, int[] oldWords, int[] newWords,
        int[] oldIds, int[] newIds, bool[] oldSeparators, bool[] newSeparators) {
        var matches = new List<OfficeDiffMatch>(wordMatches.Count);
        int runOld = 0, runNew = 0, runLength = 0;
        void Extend(int oldIndex, int newIndex, int length) {
            if (length == 0) return;
            if (runLength > 0 && runOld + runLength == oldIndex && runNew + runLength == newIndex) {
                runLength += length;
                return;
            }

            if (runLength > 0) matches.Add(new OfficeDiffMatch(runOld, runNew, runLength));
            runOld = oldIndex;
            runNew = newIndex;
            runLength = length;
        }

        bool Same(int oldIndex, int newIndex) => oldSeparators[oldIndex] && newSeparators[newIndex] && oldIds[oldIndex] == newIds[newIndex];
        int oldCursor = 0, newCursor = 0;
        void Gap(int oldEnd, int newEnd) {
            int after = 0;
            while (oldCursor + after < oldEnd && newCursor + after < newEnd && Same(oldCursor + after, newCursor + after)) after++;
            Extend(oldCursor, newCursor, after);
            int before = 0;
            while (oldEnd - before > oldCursor + after && newEnd - before > newCursor + after && Same(oldEnd - before - 1, newEnd - before - 1)) before++;
            Extend(oldEnd - before, newEnd - before, before);
        }

        foreach (OfficeDiffMatch match in wordMatches) {
            for (int offset = 0; offset < match.Length; offset++) {
                int oldIndex = oldWords[match.OldStart + offset];
                int newIndex = newWords[match.NewStart + offset];
                Gap(oldIndex, newIndex);
                Extend(oldIndex, newIndex, 1);
                oldCursor = oldIndex + 1;
                newCursor = newIndex + 1;
            }
        }

        Gap(oldIds.Length, newIds.Length);
        if (runLength > 0) matches.Add(new OfficeDiffMatch(runOld, runNew, runLength));
        return matches;
    }

    private static void Intern<T>(IReadOnlyList<T> oldItems, IReadOnlyList<T> newItems, IEqualityComparer<T> comparer, int[] oldIds, int[] newIds,
        CancellationToken cancellationToken) {
        var ids = new Dictionary<InternKey<T>, int>(new InternKeyComparer<T>(comparer));
        int IdOf(T item) {
            var key = new InternKey<T>(item);
            if (!ids.TryGetValue(key, out int id)) {
                id = ids.Count;
                ids.Add(key, id);
            }

            return id;
        }

        for (int index = 0; index < oldItems.Count; index++) {
            if ((index & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            oldIds[index] = IdOf(oldItems[index]);
        }

        for (int index = 0; index < newItems.Count; index++) {
            if ((index & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            newIds[index] = IdOf(newItems[index]);
        }
    }

    // Wraps items so null can be a dictionary key and still go through the caller's comparer.
    private readonly struct InternKey<T> {
        internal InternKey(T value) => Value = value;

        internal T Value { get; }
    }

    private sealed class InternKeyComparer<T> : IEqualityComparer<InternKey<T>> {
        private readonly IEqualityComparer<T> _comparer;
        private int? _nullHash;

        internal InternKeyComparer(IEqualityComparer<T> comparer) => _comparer = comparer;

        public bool Equals(InternKey<T> x, InternKey<T> y) => _comparer.Equals(x.Value, y.Value);

        public int GetHashCode(InternKey<T> obj) => obj.Value is null ? _nullHash ??= NullHash(_comparer) : _comparer.GetHashCode(obj.Value);

        // Asked only when a null item is interned. A comparer that equates null with another value must
        // hash both alike; one that rejects null (StringComparer.Ordinal throws ArgumentNullException,
        // a comparer that dereferences its argument throws NullReferenceException) never equates it with
        // anything, so any fixed hash is safe.
        private static int NullHash(IEqualityComparer<T> comparer) {
            try {
                return comparer.GetHashCode(default!);
            } catch (Exception exception) when (exception is ArgumentNullException or NullReferenceException) {
                return 0;
            }
        }
    }

    private static IReadOnlyList<OfficeDiffEdit> BuildEdits(IReadOnlyList<OfficeDiffMatch> matches, int oldCount, int newCount) {
        var edits = new List<OfficeDiffEdit>(matches.Count * 3 + 2);
        int oldCursor = 0;
        int newCursor = 0;
        foreach (OfficeDiffMatch match in matches) {
            AddGap(edits, oldCursor, match.OldStart, newCursor, match.NewStart);
            edits.Add(new OfficeDiffEdit(OfficeDiffOperation.Equal, match.OldStart, match.Length, match.NewStart, match.Length));
            oldCursor = match.OldStart + match.Length;
            newCursor = match.NewStart + match.Length;
        }

        AddGap(edits, oldCursor, oldCount, newCursor, newCount);
        return edits;
    }

    private static void AddGap(List<OfficeDiffEdit> edits, int oldStart, int oldEnd, int newStart, int newEnd) {
        if (oldEnd > oldStart) edits.Add(new OfficeDiffEdit(OfficeDiffOperation.Delete, oldStart, oldEnd - oldStart, newStart, 0));
        if (newEnd > newStart) edits.Add(new OfficeDiffEdit(OfficeDiffOperation.Insert, oldEnd, 0, newStart, newEnd - newStart));
    }

    // About five words. A longer unchanged run is text a reader recognises, however large the changes around it are.
    private const long LongestMergedRun = 32;

    // Removes a short unchanged run when it is no heavier than the changes on either side of it, so
    // "the quick fox" -> "a slow fox" reads as one replacement rather than word, space, word fragments.
    private static IReadOnlyList<OfficeDiffMatch> CleanupSemantic<T>(IReadOnlyList<OfficeDiffMatch> source, IReadOnlyList<T> oldItems,
        IReadOnlyList<T> newItems, Func<T, int> weight) {
        long[] oldPrefix = PrefixWeights(oldItems, weight);
        long[] newPrefix = PrefixWeights(newItems, weight);

        // Removing a run changes only its neighbours, so the surviving runs are kept on a stack and the
        // top is re-checked after each removal. Every run is pushed and popped at most once.
        bool Removable(OfficeDiffMatch? previous, OfficeDiffMatch match, OfficeDiffMatch? next) {
            int oldBefore = previous is { } p ? p.OldStart + p.Length : 0;
            int newBefore = previous is { } q ? q.NewStart + q.Length : 0;
            int oldAfter = next is { } n ? n.OldStart : oldItems.Count;
            int newAfter = next is { } m ? m.NewStart : newItems.Count;
            long before = Math.Max(oldPrefix[match.OldStart] - oldPrefix[oldBefore], newPrefix[match.NewStart] - newPrefix[newBefore]);
            long after = Math.Max(oldPrefix[oldAfter] - oldPrefix[match.OldStart + match.Length], newPrefix[newAfter] - newPrefix[match.NewStart + match.Length]);
            long own = oldPrefix[match.OldStart + match.Length] - oldPrefix[match.OldStart];
            return before > 0 && after > 0 && own <= LongestMergedRun && own <= before && own <= after;
        }

        var kept = new List<OfficeDiffMatch>(source.Count);
        for (int index = 0; index < source.Count; index++) {
            OfficeDiffMatch? next = index + 1 < source.Count ? source[index + 1] : null;
            if (!Removable(kept.Count == 0 ? null : kept[kept.Count - 1], source[index], next)) {
                kept.Add(source[index]);
                continue;
            }

            while (kept.Count > 0 && Removable(kept.Count > 1 ? kept[kept.Count - 2] : null, kept[kept.Count - 1], next)) kept.RemoveAt(kept.Count - 1);
        }

        return kept;
    }

    private static long[] PrefixWeights<T>(IReadOnlyList<T> items, Func<T, int> weight) {
        long[] prefix = new long[items.Count + 1];
        for (int index = 0; index < items.Count; index++) prefix[index + 1] = prefix[index] + Math.Max(0, weight(items[index]));
        return prefix;
    }
}

/// <summary>Token comparer used by the text helpers; equality and hashing work on a normalized key.</summary>
internal sealed class OfficeTextTokenComparer : IEqualityComparer<OfficeDiffToken> {
    private readonly bool _ignoreCase;
    private readonly bool _ignoreWhitespace;
    private readonly bool _lines;

    private OfficeTextTokenComparer(bool ignoreCase, bool ignoreWhitespace, bool lines) {
        _ignoreCase = ignoreCase;
        _ignoreWhitespace = ignoreWhitespace;
        _lines = lines;
    }

    internal static OfficeTextTokenComparer ForLines(OfficeDiffOptions? options) => new OfficeTextTokenComparer(options?.IgnoreCase == true, options?.IgnoreWhitespace == true, lines: true);

    internal static OfficeTextTokenComparer ForWords(OfficeDiffOptions? options) => new OfficeTextTokenComparer(options?.IgnoreCase == true, options?.IgnoreWhitespace == true, lines: false);

    internal static OfficeTextTokenComparer ForCharacters(OfficeDiffOptions? options) => new OfficeTextTokenComparer(options?.IgnoreCase == true, ignoreWhitespace: false, lines: false);

    internal string Key(OfficeDiffToken token) {
        string text = token.Text ?? string.Empty;
        if (_ignoreWhitespace) {
            if (_lines || token.Kind == OfficeTextTokenKind.Line) text = string.Join(" ", text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
            else if (token.Kind == OfficeTextTokenKind.Whitespace) text = " ";
        }

        return _ignoreCase ? text.ToUpperInvariant() : text;
    }

    public bool Equals(OfficeDiffToken x, OfficeDiffToken y) => string.Equals(Key(x), Key(y), StringComparison.Ordinal);

    public int GetHashCode(OfficeDiffToken obj) => StringComparer.Ordinal.GetHashCode(Key(obj));
}
