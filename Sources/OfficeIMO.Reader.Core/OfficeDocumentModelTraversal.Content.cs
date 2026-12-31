namespace OfficeIMO.Reader;

internal static partial class OfficeDocumentModelTraversal {
    /// <summary>One entry of the canonical content order, before it is handed out as a content item.</summary>
    internal readonly struct ContentEntry {
        internal ContentEntry(OfficeDocumentBlock? block, ReaderTable? table, ReaderChunk? chunk, ReaderLocation? location, long encounter) {
            Block = block; Table = table; Chunk = chunk; Location = location; Encounter = encounter;
        }
        internal OfficeDocumentBlock? Block { get; }
        internal ReaderTable? Table { get; }
        internal ReaderChunk? Chunk { get; }
        internal ReaderLocation? Location { get; }
        internal long Encounter { get; }
    }

    internal static IEnumerable<OfficeDocumentContentItem> Content(OfficeDocumentReadResult document) =>
        ContentEntries(document).Select(static entry => new OfficeDocumentContentItem(entry.Block, entry.Table, entry.Chunk, entry.Location)).ToArray();

    internal static IReadOnlyList<ContentEntry> ContentEntries(OfficeDocumentReadResult document) {
        var items = new List<ContentEntry>(Math.Max(document.Blocks?.Count ?? 0, 4));
        bool hasBlockText = false;
        foreach (OfficeDocumentBlock block in Blocks(document)) {
            items.Add(new(block, null, null, block.Location, (long)items.Count * 2));
            hasBlockText = hasBlockText || !string.IsNullOrWhiteSpace(block.Text);
        }
        int blockCount = items.Count;
        if (!hasBlockText) {
            IReadOnlyList<ReaderChunk> chunks = document.Chunks ?? Array.Empty<ReaderChunk>();
            if (items.Capacity < blockCount + chunks.Count) items.Capacity = blockCount + chunks.Count;
            foreach (ReaderChunk chunk in chunks)
                if (chunk != null) items.Add(new(null, null, chunk, chunk.Location, (long)items.Count * 2));
        }
        Dictionary<string, List<ContentEntry>>? anchors = null;
        foreach (ReaderTable table in Tables(document)) {
            ReaderLocation? location = table.Location;
            long order = (long)items.Count * 2;
            if (!string.IsNullOrWhiteSpace(location?.BlockAnchor)
                && (anchors ??= IndexAnchors(items, blockCount)).TryGetValue(location!.BlockAnchor!, out var positions)) {
                // Readers can reuse a local anchor on different pages, slides, sheets or paths.
                // Only ambiguity among compatible containers prevents a reliable position.
                var matches = positions.Where(position => SameContainerWhenKnown(location, position.Location!)).Take(2).ToArray();
                if (matches.Length == 1) {
                    location = MergeLocation(location, matches[0].Location!, location?.TableIndex);
                    order = matches[0].Encounter + 1;
                }
            }
            items.Add(new(null, table, null, location, order));
        }
        return OrderSourceItems(items, static item => item.Location, document.Pages, static item => item.Encounter);
    }

    private static Dictionary<string, List<ContentEntry>> IndexAnchors(List<ContentEntry> items, int blockCount) {
        var anchors = new Dictionary<string, List<ContentEntry>>(StringComparer.Ordinal);
        for (int index = 0; index < blockCount; index++) {
            string? anchor = items[index].Location?.BlockAnchor;
            if (string.IsNullOrWhiteSpace(anchor)) continue;
            if (!anchors.TryGetValue(anchor!, out var positions)) anchors.Add(anchor!, positions = new());
            positions.Add(items[index]);
        }
        return anchors;
    }

    /// <summary>Matches source containers without treating absent provenance as a conflicting container.</summary>
    internal static bool SameContainerWhenKnown(ReaderLocation left, ReaderLocation right) =>
        (string.IsNullOrWhiteSpace(left.Path) || string.IsNullOrWhiteSpace(right.Path) || left.Path == right.Path)
        && (!left.PageNumber.HasValue || !right.PageNumber.HasValue || left.PageNumber == right.PageNumber)
        && (!left.Slide.HasValue || !right.Slide.HasValue || left.Slide == right.Slide)
        && (string.IsNullOrWhiteSpace(left.Sheet) || string.IsNullOrWhiteSpace(right.Sheet) || left.Sheet == right.Sheet);

    private readonly struct SourceOrderKey : IComparable<SourceOrderKey> {
        private readonly int _pathIndex;
        private readonly long _logicalOrder;
        private readonly (int Kind, long Number) _container;
        private readonly int _blockPosition;
        private readonly long _encounter;

        internal SourceOrderKey(int pathIndex, long logicalOrder, (int Kind, long Number) container, int blockPosition, long encounter, int index) {
            _pathIndex = pathIndex; _logicalOrder = logicalOrder; _container = container;
            _blockPosition = blockPosition; _encounter = encounter; Index = index;
        }
        internal int Index { get; }

        public int CompareTo(SourceOrderKey other) {
            int comparison = _pathIndex.CompareTo(other._pathIndex);
            if (comparison != 0) return comparison;
            comparison = _logicalOrder.CompareTo(other._logicalOrder);
            if (comparison != 0) return comparison;
            comparison = _container.CompareTo(other._container);
            if (comparison != 0) return comparison;
            comparison = _blockPosition.CompareTo(other._blockPosition);
            if (comparison != 0) return comparison;
            comparison = _encounter.CompareTo(other._encounter);
            return comparison != 0 ? comparison : Index.CompareTo(other.Index);
        }
    }

    /// <summary>Puts items in canonical source order. Items already in that order are returned as they are.</summary>
    private static IReadOnlyList<T> OrderSourceItems<T>(IReadOnlyList<T> items, Func<T, ReaderLocation?> locationSelector,
        IEnumerable<OfficeDocumentPage>? pages = null, Func<T, long>? encounterOrder = null) {
        var pathOrder = new Dictionary<string, int>(StringComparer.Ordinal);
        string? lastPath = null;
        void RegisterPath(string? path) {
            if (ReferenceEquals(path, lastPath)) return;
            lastPath = path;
            if (!string.IsNullOrWhiteSpace(path) && !pathOrder.ContainsKey(path!)) pathOrder.Add(path!, pathOrder.Count);
        }
        var sheetOrder = new Dictionary<string, int>(StringComparer.Ordinal);
        void RegisterSheet(string? sheet) {
            if (!string.IsNullOrWhiteSpace(sheet) && !sheetOrder.ContainsKey(sheet!)) sheetOrder.Add(sheet!, sheetOrder.Count);
        }
        foreach (OfficeDocumentPage page in pages ?? Array.Empty<OfficeDocumentPage>()) {
            ReaderLocation? location = page?.ResolvedLocation;
            RegisterPath(location?.Path);
            RegisterSheet(location?.Sheet);
        }
        for (int index = 0; index < items.Count; index++) {
            ReaderLocation? location = locationSelector(items[index]);
            RegisterPath(location?.Path);
            RegisterSheet(location?.Sheet);
        }
        SourceOrderKey KeyOf(int index) {
            T item = items[index];
            ReaderLocation? location = locationSelector(item);
            location = location?.PicturePlace?.Host ?? location;
            return new SourceOrderKey(!string.IsNullOrWhiteSpace(location?.Path) ? pathOrder[location!.Path!] : int.MaxValue,
                location?.LogicalOrder ?? long.MaxValue, BuildContainerOrderKey(location, sheetOrder), BuildBlockPosition(location),
                encounterOrder?.Invoke(item) ?? index, index);
        }
        // Most readers write their items in source order, which one comparison per item confirms.
        int sorted = 1;
        if (items.Count > 0) {
            SourceOrderKey previous = KeyOf(0);
            for (; sorted < items.Count; sorted++) {
                SourceOrderKey current = KeyOf(sorted);
                if (previous.CompareTo(current) > 0) break;
                previous = current;
            }
        }
        if (sorted >= items.Count) return items;

        // Each item's key is computed once; the comparison then only reads it.
        var keys = new SourceOrderKey[items.Count];
        for (int index = 0; index < keys.Length; index++) keys[index] = KeyOf(index);
        Array.Sort(keys);
        var result = new T[keys.Length];
        for (int index = 0; index < keys.Length; index++) result[index] = items[keys[index].Index];
        return result;
    }
}
