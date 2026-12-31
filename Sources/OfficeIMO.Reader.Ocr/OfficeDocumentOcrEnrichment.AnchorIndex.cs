namespace OfficeIMO.Reader;

public static partial class OfficeDocumentOcrEnrichmentExtensions {
    /// <summary>Finds the content of a page or around it without a search through the whole document for every recognized text.</summary>
    private sealed class AnchorIndex {
        private readonly IReadOnlyList<Anchor> _anchors;
        private readonly Dictionary<(string? Path, bool HasOrder, bool HasSelection), List<Sequence>> _sequences = new();
        private ILookup<(char Kind, int Number, string? Name, int? Selection), int>? _containers;
        private int[]? _highestStarts;

        internal AnchorIndex(IReadOnlyList<Anchor> anchors) => _anchors = anchors;

        internal int Count => _anchors.Count;
        internal Anchor this[int index] => _anchors[index];
        internal IReadOnlyList<Anchor> Items => _anchors;

        /// <summary>Returns the last anchor in the same page, slide, sheet or file, or -1.</summary>
        internal int FindLast(ReaderLocation location) {
            _containers ??= ReaderContainers.Group(Enumerable.Range(0, _anchors.Count), index => _anchors[index].Location);
            int last = -1;
            foreach (int index in _containers[ReaderContainers.GetKey(location)]) {
                Anchor anchor = _anchors[index];
                if (IsSamePath(location, anchor.Location) && (Occurrence(location, anchor) is not int occurrence || occurrence == anchor.Occurrence)) last = index;
            }
            return last;
        }

        /// <summary>Returns the first anchor that starts at or after a position, or the number of anchors.</summary>
        internal int FindStart(int position) {
            if (_highestStarts == null) {
                _highestStarts = new int[_anchors.Count];
                for (int index = 0, highest = int.MinValue; index < _anchors.Count; index++) _highestStarts[index] = highest = Math.Max(highest, _anchors[index].Start);
            }
            return FindFirst(_highestStarts.Length, index => _highestStarts[index] >= position);
        }

        /// <summary>
        /// Finds the last anchor whose page or slide precedes that of a location, and the first one that does not; -1 when there is
        /// none. Pages selected in another order carry that order, and a page selected again the index of its selection.
        /// </summary>
        internal (int Before, int Later) FindAround(ReaderLocation location) {
            bool hasOrder = location.LogicalOrder != null, hasSelection = location.PageNumber != null && location.SourceBlockIndex != null;
            var key = (string.IsNullOrWhiteSpace(location.Path) ? null : location.Path, hasOrder, hasSelection);
            if (!_sequences.TryGetValue(key, out List<Sequence>? sequences)) _sequences.Add(key, sequences = BuildSequences(location, hasOrder, hasSelection));
            int before = -1, later = -1;
            foreach (Sequence sequence in sequences) {
                (int previous, int next) = sequence.FindAround(GetOrder(location, location.SourceBlockIndex, sequence.HasOrder, sequence.HasSelection));
                before = Math.Max(before, previous);
                if (next >= 0 && (later < 0 || next < later)) later = next;
            }
            return (before, later);
        }

        private List<Sequence> BuildSequences(ReaderLocation location, bool hasOrder, bool hasSelection) =>
            Enumerable.Range(0, _anchors.Count).Where(index => Number(_anchors[index].Location) != null && IsSamePath(location, _anchors[index].Location))
                .GroupBy(index => (HasOrder: hasOrder && _anchors[index].Location!.LogicalOrder != null, HasSelection: hasSelection && _anchors[index].Occurrence != null))
                .Select(group => new Sequence(group.Key.HasOrder, group.Key.HasSelection, group.ToArray(),
                    index => GetOrder(_anchors[index].Location!, _anchors[index].Occurrence, group.Key.HasOrder, group.Key.HasSelection))).ToList();

        private static (long, long) GetOrder(ReaderLocation location, int? selection, bool hasOrder, bool hasSelection) =>
            (hasOrder ? location.LogicalOrder!.Value : 0, hasSelection ? selection!.Value : Number(location)!.Value);

        /// <summary>Anchors that are compared alike. They need not be sorted, so the extremes before and after each one are kept.</summary>
        private sealed class Sequence {
            private readonly int[] _indexes;
            private readonly (long, long)[] _highestBefore, _lowestAfter;

            internal Sequence(bool hasOrder, bool hasSelection, int[] indexes, Func<int, (long, long)> getOrder) {
                (HasOrder, HasSelection, _indexes) = (hasOrder, hasSelection, indexes);
                _highestBefore = indexes.Select(getOrder).ToArray();
                _lowestAfter = ((long, long)[])_highestBefore.Clone();
                for (int index = 1; index < indexes.Length; index++) {
                    if (_highestBefore[index].CompareTo(_highestBefore[index - 1]) < 0) _highestBefore[index] = _highestBefore[index - 1];
                }
                for (int index = indexes.Length - 2; index >= 0; index--) {
                    if (_lowestAfter[index].CompareTo(_lowestAfter[index + 1]) > 0) _lowestAfter[index] = _lowestAfter[index + 1];
                }
            }

            internal bool HasOrder { get; }
            internal bool HasSelection { get; }

            internal (int Before, int Later) FindAround((long, long) order) {
                int before = FindFirst(_indexes.Length, index => _lowestAfter[index].CompareTo(order) >= 0) - 1;
                int later = FindFirst(_indexes.Length, index => _highestBefore[index].CompareTo(order) >= 0);
                return (before < 0 ? -1 : _indexes[before], later == _indexes.Length ? -1 : _indexes[later]);
            }
        }

        /// <summary>Returns the first index from which on a condition holds, or the count.</summary>
        private static int FindFirst(int count, Func<int, bool> holds) {
            int low = 0;
            while (low < count) {
                int middle = low + (count - low) / 2;
                if (holds(middle)) count = middle;
                else low = middle + 1;
            }
            return low;
        }
    }
}
