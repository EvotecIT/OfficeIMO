using System.Runtime.CompilerServices;

namespace OfficeIMO.Html;

/// <summary>
/// Positions of each boundary's entries in an immutable, offset-ordered forced-break list. A long document folds
/// its next boundary once per page, so the fold reads that boundary's entries instead of every later break.
/// </summary>
internal static class HtmlRenderForcedBreakBoundaryIndex {
    // Short lists are scanned directly; an index costs more than it saves there.
    private const int IndexedCount = 16;
    private static readonly ConditionalWeakTable<IReadOnlyList<HtmlRenderForcedBreak>, Dictionary<object, List<int>>> Indexes = new();
    private static readonly ConditionalWeakTable<IReadOnlyList<HtmlRenderForcedBreak>, int[]> UnprojectedPositions = new();

    /// <summary>
    /// The ascending positions of the entries whose boundary is <paramref name="boundary"/>. <paramref name="inspected"/>
    /// reports the entries a scan or index build examined, and is zero when an existing index answered.
    /// </summary>
    internal static IReadOnlyList<int> Of(IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks, object boundary, out int inspected) {
        if (forcedBreaks.Count <= IndexedCount) {
            inspected = forcedBreaks.Count;
            return Scan(forcedBreaks, boundary);
        }
        inspected = 0;
        if (!Indexes.TryGetValue(forcedBreaks, out Dictionary<object, List<int>>? index)) {
            // Another thread may build the same index concurrently; each caller charges the build it may have run.
            inspected = forcedBreaks.Count;
            index = Indexes.GetValue(forcedBreaks, Build);
        }
        return index.TryGetValue(boundary, out List<int>? positions) ? positions : Array.Empty<int>();
    }

    /// <summary>
    /// The first position from <paramref name="position"/> on whose break is not realized by space before it yet, or
    /// the count of the list. A laid out block can hold a realized break for each of its pages.
    /// </summary>
    internal static int NextUnprojected(IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks, int position, out int inspected) {
        inspected = 0;
        if (position >= forcedBreaks.Count) return forcedBreaks.Count;
        if (forcedBreaks.Count <= IndexedCount) {
            while (position < forcedBreaks.Count && forcedBreaks[position].Projected) {
                position++;
                inspected++;
            }
            return position;
        }
        if (!UnprojectedPositions.TryGetValue(forcedBreaks, out int[]? next)) {
            inspected = forcedBreaks.Count;
            next = UnprojectedPositions.GetValue(forcedBreaks, BuildUnprojectedPositions);
        }
        return next[position];
    }

    private static int[] BuildUnprojectedPositions(IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks) {
        var next = new int[forcedBreaks.Count];
        int following = forcedBreaks.Count;
        for (int position = forcedBreaks.Count - 1; position >= 0; position--) {
            if (!forcedBreaks[position].Projected) following = position;
            next[position] = following;
        }
        return next;
    }

    /// <summary>The first position in <paramref name="positions"/> that is at least <paramref name="value"/>.</summary>
    internal static int FirstAtOrAfter(IReadOnlyList<int> positions, int value) {
        int low = 0;
        int high = positions.Count;
        while (low < high) {
            int middle = low + ((high - low) >> 1);
            if (positions[middle] < value) low = middle + 1;
            else high = middle;
        }
        return low;
    }

    private static List<int> Scan(IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks, object boundary) {
        var positions = new List<int>();
        for (int index = 0; index < forcedBreaks.Count; index++) {
            if (ReferenceEquals(forcedBreaks[index].Boundary, boundary)) positions.Add(index);
        }
        return positions;
    }

    private static Dictionary<object, List<int>> Build(IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks) {
        var index = new Dictionary<object, List<int>>(ReferenceComparer.Instance);
        for (int position = 0; position < forcedBreaks.Count; position++) {
            object boundary = forcedBreaks[position].Boundary;
            if (!index.TryGetValue(boundary, out List<int>? positions)) {
                positions = new List<int>();
                index.Add(boundary, positions);
            }
            positions.Add(position);
        }
        return index;
    }

    private sealed class ReferenceComparer : IEqualityComparer<object> {
        internal static readonly ReferenceComparer Instance = new();

        public new bool Equals(object? x, object? y) => ReferenceEquals(x, y);

        public int GetHashCode(object obj) => RuntimeHelpers.GetHashCode(obj);
    }
}
