namespace OfficeIMO.Pdf;

internal static partial class PdfTaggedPageOrganizer {
    /// <summary>
    /// What the outputs of one extraction session share, so a part costs its own content and not the whole document again:
    /// the forked objects, the source's navigation, and from the second output on, which structure elements belong to a single page. Not thread-safe.
    /// </summary>
    internal sealed class SharedSource {
        private readonly List<PdfIndirectObject> _copied = new();
        private Dictionary<int, PdfIndirectObject>? _forks;
        private Dictionary<int, PdfIndirectObject>? _rented;
        private Dictionary<int, int>? _elementPages;
        private NavigationIndex? _index;
        private int _outputs;

        /// <summary>The source's parent-tree entries, once an output has read them.</summary>
        internal SortedDictionary<int, PdfObject>? ParentTree { get; set; }

        /// <summary>The structure-tree nodes that the current output added.</summary>
        internal List<int> AddedObjects { get; } = new();

        /// <summary>The navigation of the source, which every output reads.</summary>
        internal NavigationIndex GetIndex(PdfReadDocument document, CancellationToken token) => _index ??= new NavigationIndex(document, token);

        /// <summary>Lends the forks to one output. An output that fails does not return them, and the next one gets new ones.</summary>
        internal Dictionary<int, PdfIndirectObject> Rent(PdfReadDocument document, CancellationToken token) {
            if (++_outputs == 2) _elementPages = FindElementPages(document, token);
            Dictionary<int, PdfIndirectObject>? forks = _forks;
            if (forks is null) _copied.Clear();
            _forks = null;
            AddedObjects.Clear();
            return _rented = forks ?? PdfDocumentObjectGraphRewriter.ForkObjects(document.Objects, _copied);
        }

        /// <summary>Undoes the edits of a finished output, which added <paramref name="pagesObject"/> and <see cref="AddedObjects"/>.</summary>
        internal void Return(int pagesObject) {
            Dictionary<int, PdfIndirectObject> forks = _rented!;
            forks.Remove(pagesObject);
            foreach (int number in AddedObjects) forks.Remove(number);
            foreach (PdfIndirectObject copied in _copied) copied.DiscardCopy();
            _copied.Clear();
            _forks = forks;
        }

        /// <summary>The page that holds everything below a structure element, or null when there is no single one.</summary>
        internal int? GetElementPage(int element) =>
            _elementPages is not null && _elementPages.TryGetValue(element, out int page) ? page : null;

        // Follows PruneStructure. A tree with anything it refuses gets no index, so every output still walks and refuses it.
        private static Dictionary<int, int>? FindElementPages(PdfReadDocument document, CancellationToken token) {
            const int None = 0, Several = -1;
            Dictionary<int, PdfIndirectObject> objects = document.Objects;
            if (document.Security.RootObjectNumber is not int number || !objects.TryGetValue(number, out var catalog) ||
                (catalog.ReadOnlyValue as PdfDictionary)?.Items.TryGetValue("StructTreeRoot", out var value) != true ||
                PdfObjectLookup.ResolveReadOnly(objects, value) is not PdfDictionary root || !root.Items.TryGetValue("K", out var kids)) return null;
            var pages = new Dictionary<int, int>(); var visited = new HashSet<int>(); bool refused = false;
            Visit(kids, null, 0);
            return refused ? null : pages;

            int Visit(PdfObject item, int? inheritedPage, int depth) {
                token.ThrowIfCancellationRequested();
                if (refused || depth > 256) return Refuse();
                var resolved = PdfObjectLookup.ResolveReadOnly(objects, item);
                if (resolved is PdfArray array) {
                    int all = None;
                    foreach (var child in array.Items) {
                        int next = Visit(child, inheritedPage, depth + 1);
                        all = all == None || all == next ? next : next == None ? all : Several;
                    }
                    return all;
                }
                if (resolved is PdfNumber) return inheritedPage ?? Refuse();
                if (resolved is not PdfDictionary dictionary) return Refuse();
                int? page = dictionary.Items.TryGetValue("Pg", out var pageValue) && pageValue is PdfReference owner ? owner.ObjectNumber : inheritedPage;
                string? type = dictionary.Get<PdfName>("Type")?.Name;
                bool content = type is "MCR" or "OBJR" || type == null && dictionary.Items.ContainsKey("MCID");
                if (item is PdfReference target ? !visited.Add(target.ObjectNumber) : !content) return Refuse();
                if (content) return page ?? Refuse();
                int result = dictionary.Items.TryGetValue("K", out var children) ? Visit(children, page, depth + 1) : page ?? Several;
                if (result > None) pages[((PdfReference)item).ObjectNumber] = result;
                return result;
            }
            int Refuse() { refused = true; return Several; }
        }
    }
}
