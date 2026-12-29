namespace OfficeIMO.Pdf;

internal sealed partial class PdfReadDocument {
    // Callers follow the children of a bookmark on the call stack, so the depth stays bounded.
    private const int MaxReadOutlineDepth = 256;
    private bool _outlinesBeyondDepth;

    /// <summary>Why <see cref="Bookmarks"/> can't be written back, when it doesn't hold the whole outline.</summary>
    internal InvalidOperationException? GetIncompleteOutlinesError() {
        _ = Bookmarks;
        return !_outlinesBeyondDepth ? null
            : new InvalidOperationException("The PDF nests bookmarks more than " +
                MaxReadOutlineDepth.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " levels deep. Editing or combining them would lose the deeper bookmarks.");
    }

    // Every item is read once, so the number of objects in the file bounds the walk.
    private IReadOnlyList<PdfBookmarkItem> ExtractOutlines(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDictionary? catalog = FindCatalog();
        if (catalog is null ||
            !catalog.Items.TryGetValue("Outlines", out var outlinesObj) ||
            ResolveDict(outlinesObj) is not PdfDictionary outlines ||
            !outlines.Items.TryGetValue("First", out var firstObj)) {
            return Array.Empty<PdfBookmarkItem>();
        }

        var visited = new HashSet<int>();
        var roots = new List<PdfBookmarkItem>();
        // The next sibling to read and the list it belongs to, one for each open level.
        var pending = new Stack<(PdfObject? Item, List<PdfBookmarkItem> Siblings)>();
        pending.Push((firstObj, roots));
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            (PdfObject? currentObj, List<PdfBookmarkItem> siblings) = pending.Pop();
            if (ResolveDict(currentObj) is not PdfDictionary current ||
                currentObj is PdfReference reference && !visited.Add(reference.ObjectNumber)) {
                continue;
            }

            int level = pending.Count + 1;
            string title = current.Get<PdfStringObj>("Title")?.Value ?? string.Empty;
            var (pageNumber, destinationTop, destinationMode, destinationLeft, destinationBottom, destinationRight, destinationZoom) = GetOutlineDestination(current, cancellationToken);
            bool isExpanded = !current.Items.TryGetValue("Count", out var countObject) ||
                ResolveObject(countObject) is not PdfNumber countNumber ||
                countNumber.Value >= 0D;
            var children = new List<PdfBookmarkItem>();
            siblings.Add(new PdfBookmarkItem(title, level, pageNumber, destinationTop, isExpanded, children.AsReadOnly(), destinationMode, destinationLeft, destinationBottom, destinationRight, destinationZoom));

            // The level stays open after its last item while that item's children are read, so the stack depth is the level.
            pending.Push((current.Items.TryGetValue("Next", out var nextObj) ? nextObj : null, siblings));
            if (current.Items.TryGetValue("First", out var childObj) && ResolveDict(childObj) is not null) {
                if (level < MaxReadOutlineDepth) pending.Push((childObj, children));
                else _outlinesBeyondDepth = true;
            }
        }

        return roots.AsReadOnly();
    }
}
