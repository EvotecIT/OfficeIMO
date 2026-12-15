namespace OfficeIMO.Pdf;

internal sealed partial class PdfReadDocument {
    private const int MaxReadOutlineDepth = 64;
    private const int MaxReadOutlineItems = 2048;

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
        int remainingItems = MaxReadOutlineItems;
        return ReadOutlineSiblings(firstObj, 1, visited, ref remainingItems, cancellationToken).AsReadOnly();
    }

    private List<PdfBookmarkItem> ReadOutlineSiblings(PdfObject firstObj, int level, HashSet<int> visited, ref int remainingItems, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var items = new List<PdfBookmarkItem>();
        if (level > MaxReadOutlineDepth || remainingItems <= 0) {
            return items;
        }

        PdfObject? currentObj = firstObj;

        while (remainingItems > 0 && currentObj is not null && ResolveDict(currentObj) is PdfDictionary current) {
            cancellationToken.ThrowIfCancellationRequested();
            int objectNumber = currentObj is PdfReference reference ? reference.ObjectNumber : FindObjectNumberFor(current, cancellationToken);
            if (objectNumber > 0 && !visited.Add(objectNumber)) {
                break;
            }

            remainingItems--;
            string title = current.Get<PdfStringObj>("Title")?.Value ?? string.Empty;
            var (pageNumber, destinationTop, destinationMode, destinationLeft, destinationBottom, destinationRight, destinationZoom) = GetOutlineDestination(current, cancellationToken);
            bool isExpanded = !current.Items.TryGetValue("Count", out var countObject) ||
                ResolveObject(countObject) is not PdfNumber countNumber ||
                countNumber.Value >= 0D;
            var children = level < MaxReadOutlineDepth && current.Items.TryGetValue("First", out var childObj)
                ? ReadOutlineSiblings(childObj, level + 1, visited, ref remainingItems, cancellationToken)
                : new List<PdfBookmarkItem>();

            items.Add(new PdfBookmarkItem(title, level, pageNumber, destinationTop, isExpanded, children.AsReadOnly(), destinationMode, destinationLeft, destinationBottom, destinationRight, destinationZoom));

            currentObj = current.Items.TryGetValue("Next", out var nextObj) ? nextObj : null;
        }

        return items;
    }
}
