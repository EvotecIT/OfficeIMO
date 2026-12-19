namespace OfficeIMO.Pdf;

internal static partial class PdfDocumentSemanticEnricher {
    /// <summary>Finds which footnote each piece of marked content belongs to, as its body or as the mark that points to it.</summary>
    private static TaggedNoteIndex? BuildTaggedNoteIndex(
        PdfReadDocument document,
        TaggedStructureGraph? graph,
        PdfUnderstandingWorkBudget budget) {
        if (graph is null) return null;
        TaggedNoteIndex? index = null;
        int? previousNote = null, previousPage = null;
        foreach (PdfStructureElementInfo note in FindNotesInOrder(graph, budget)) {
            int? lastPage = null;
            int owner = note.ObjectNumber;
            if (TryFindNoteReference(graph, note, budget, out List<PdfStructureElementInfo> reference)) {
                index ??= new TaggedNoteIndex();
                foreach (PdfStructureElementInfo element in reference) Collect(element, isBody: false);
                lastPage = null;
                Collect(note, isBody: true);
            } else {
                // A note that runs on to the next page is tagged again there without a mark.
                int? page = FindPageObject(graph, note) is int pageObject ? document.GetPageNumberForObject(pageObject, budget.CancellationToken) : null;
                if (!previousNote.HasValue || !page.HasValue || !previousPage.HasValue || page <= previousPage) continue;
                owner = previousNote.Value;
                Collect(note, isBody: true);
            }
            previousNote = owner;
            previousPage = lastPage ?? previousPage;

            void Collect(PdfStructureElementInfo root, bool isBody) {
                var pending = new Stack<PdfStructureElementInfo>();
                var visited = new HashSet<int>();
                pending.Push(root);
                while (pending.Count > 0) {
                    budget.Consume();
                    PdfStructureElementInfo element = pending.Pop();
                    if (!visited.Add(element.ObjectNumber)) continue;
                    foreach (PdfMarkedContentReference content in element.MarkedContentReferences) {
                        budget.Consume();
                        int? pageObject = content.PageObjectNumber ?? FindPageObject(graph, element);
                        int? page = pageObject.HasValue ? document.GetPageNumberForObject(pageObject.Value, budget.CancellationToken) : null;
                        if (page.HasValue) {
                            lastPage = Math.Max(lastPage ?? 0, page.Value);
                            index!.Add(page.Value, new MarkedContentKey(content.ContentStreamObjectNumber, content.MarkedContentId), owner, isBody);
                        }
                    }
                    foreach (int childNumber in element.ChildElementObjectNumbers) {
                        if (TryGetReciprocalChild(graph, element, childNumber, out PdfStructureElementInfo? child)) pending.Push(child!);
                    }
                }
            }
        }
        return index;
    }

    private static List<PdfStructureElementInfo> FindNotesInOrder(TaggedStructureGraph graph, PdfUnderstandingWorkBudget budget) {
        var notes = new List<PdfStructureElementInfo>();
        if (!graph.Tagged.StructureElements.Any(element => IsNote(graph, element))) return notes;
        var visited = new HashSet<int>();
        var pending = new Stack<PdfStructureElementInfo>();
        for (int index = graph.Tagged.StructureElements.Count - 1; index >= 0; index--) {
            budget.Consume();
            PdfStructureElementInfo element = graph.Tagged.StructureElements[index];
            bool isRoot = element.ParentObjectNumber is not int parent || !graph.StructuresByObject.ContainsKey(parent);
            if (isRoot && graph.ReachableObjectNumbers.Contains(element.ObjectNumber)) pending.Push(element);
        }
        while (pending.Count > 0) {
            budget.Consume();
            PdfStructureElementInfo element = pending.Pop();
            if (!visited.Add(element.ObjectNumber)) continue;
            if (IsNote(graph, element)) notes.Add(element);
            for (int index = element.ChildElementObjectNumbers.Count - 1; index >= 0; index--) {
                if (TryGetReciprocalChild(graph, element, element.ChildElementObjectNumbers[index], out PdfStructureElementInfo? child)) pending.Push(child!);
            }
        }
        return notes;
    }

    private static bool IsNote(TaggedStructureGraph graph, PdfStructureElementInfo element) =>
        HasResolvedRole(graph.Tagged, element, "Note") || HasResolvedRole(graph.Tagged, element, "FENote");

    private static int? FindPageObject(TaggedStructureGraph graph, PdfStructureElementInfo element) {
        PdfStructureElementInfo? current = element;
        for (int depth = 0; current is not null && depth < 64; depth++) {
            if (current.PageObjectNumber.HasValue) return current.PageObjectNumber;
            current = current.ParentObjectNumber is int parent && graph.StructuresByObject.TryGetValue(parent, out PdfStructureElementInfo? found) ? found : null;
        }
        return null;
    }

    // The mark is either inside the link or reference element that also holds the note, or is the reference
    // element just before it.
    private static bool TryFindNoteReference(
        TaggedStructureGraph graph,
        PdfStructureElementInfo note,
        PdfUnderstandingWorkBudget budget,
        out List<PdfStructureElementInfo> reference) {
        reference = new List<PdfStructureElementInfo>();
        if (note.ParentObjectNumber is not int parentNumber ||
            !graph.StructuresByObject.TryGetValue(parentNumber, out PdfStructureElementInfo? parent)) return false;
        int position = IndexOfChild(parent.ChildElementObjectNumbers, note.ObjectNumber);
        if (position < 1) return false;
        budget.Consume(position);
        bool holdsMark = HasResolvedRole(graph.Tagged, parent, "Link") || HasResolvedRole(graph.Tagged, parent, "Reference");
        for (int index = holdsMark ? 0 : position - 1; index < position; index++) {
            if (!TryGetReciprocalChild(graph, parent, parent.ChildElementObjectNumbers[index], out PdfStructureElementInfo? sibling)) continue;
            if (IsNote(graph, sibling!)) continue;
            if (holdsMark || HasResolvedRole(graph.Tagged, sibling!, "Reference") || HasResolvedRole(graph.Tagged, sibling!, "Link")) reference.Add(sibling!);
        }
        return reference.Count > 0;
    }

    private static PdfTaggedNoteSource[] BuildTaggedNoteSources(
        PdfReadPage readPage,
        PdfUnderstandingPageResult page,
        TaggedNoteIndex? index,
        PdfUnderstandingWorkBudget budget) {
        if (index is null || !index.HasPage(page.PageNumber)) return Array.Empty<PdfTaggedNoteSource>();
        var notes = new Dictionary<int, PdfTaggedNoteSource>();
        foreach (PdfTextSpan run in page.DecodedRuns) {
            budget.Consume();
            if (!run.MarkedContentId.HasValue ||
                index.Find(page.PageNumber, readPage, new MarkedContentKey(run.ContentStreamObjectNumber, run.MarkedContentId.Value)) is not { } owner) continue;
            if (!notes.TryGetValue(owner.Note, out PdfTaggedNoteSource? note)) {
                note = new PdfTaggedNoteSource(owner.Note);
                notes.Add(owner.Note, note);
            }
            (owner.IsBody ? note.BodyRuns : note.ReferenceRuns).Add(run);
        }
        return notes.Values.ToArray();
    }

    private readonly record struct TaggedNoteContent(int Note, bool IsBody);

    private sealed class TaggedNoteIndex {
        private readonly Dictionary<int, Dictionary<MarkedContentKey, TaggedNoteContent>> _pages = new();

        internal bool HasPage(int pageNumber) => _pages.ContainsKey(pageNumber);

        internal void Add(int pageNumber, MarkedContentKey key, int note, bool isBody) {
            if (!_pages.TryGetValue(pageNumber, out Dictionary<MarkedContentKey, TaggedNoteContent>? page)) {
                page = new Dictionary<MarkedContentKey, TaggedNoteContent>();
                _pages.Add(pageNumber, page);
            }
            page[key] = new TaggedNoteContent(note, isBody);
        }

        internal TaggedNoteContent? Find(int pageNumber, PdfReadPage readPage, MarkedContentKey key) {
            Dictionary<MarkedContentKey, TaggedNoteContent> page = _pages[pageNumber];
            if (page.TryGetValue(key, out TaggedNoteContent exact)) return exact;
            return key.ContentStreamObjectNumber.HasValue && readPage.IsPageContentStreamObjectNumber(key.ContentStreamObjectNumber) &&
                page.TryGetValue(new MarkedContentKey(null, key.MarkedContentId), out TaggedNoteContent unscoped) ? unscoped : null;
        }
    }
}

/// <summary>One tagged footnote and the runs of its mark and body on one page.</summary>
internal sealed class PdfTaggedNoteSource {
    internal PdfTaggedNoteSource(int objectNumber) => ObjectNumber = objectNumber;

    /// <summary>Structure element of the note, the same on every page the note continues on.</summary>
    internal int ObjectNumber { get; }
    internal HashSet<PdfTextSpan> ReferenceRuns { get; } = new();
    internal HashSet<PdfTextSpan> BodyRuns { get; } = new();
}
