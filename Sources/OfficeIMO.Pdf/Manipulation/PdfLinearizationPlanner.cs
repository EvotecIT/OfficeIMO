namespace OfficeIMO.Pdf;

/// <summary>Builds the deterministic object ownership and ordering plan required by a linearized PDF.</summary>
internal static class PdfLinearizationPlanner {
    private static readonly string[] InheritedPageKeys = {
        "Resources", "MediaBox", "CropBox", "Rotate", "BleedBox", "TrimBox", "ArtBox"
    };

    // A viewer needs these catalog entries to open the document, so their objects precede the first page (PDF 1.7, F.3.4).
    private static readonly string[] DocumentOpenKeys = { "ViewerPreferences", "PageMode", "Threads", "OpenAction", "AcroForm" };

    internal static PdfLinearizationPlan Create(Dictionary<int, PdfIndirectObject> objects, int catalogObjectNumber) {
        Guard.NotNull(objects, nameof(objects));
        if (!objects.TryGetValue(catalogObjectNumber, out PdfIndirectObject? catalogObject) ||
            catalogObject.Value is not PdfDictionary catalog) {
            throw new ArgumentException("PDF catalog object is unavailable for linearization.", nameof(catalogObjectNumber));
        }

        var pageObjectNumbers = new List<int>();
        var pageTreeObjectNumbers = new HashSet<int>();
        if (!catalog.Items.TryGetValue("Pages", out PdfObject? pagesRoot)) {
            throw new InvalidOperationException("PDF catalog does not contain a page tree.");
        }

        CollectPages(pagesRoot, objects, pageObjectNumbers, pageTreeObjectNumbers, new HashSet<int>());
        if (pageObjectNumbers.Count == 0) throw new InvalidOperationException("PDF does not contain any indirect page objects to linearize.");

        var pageObjectSet = new HashSet<int>(pageObjectNumbers);
        for (int index = 0; index < pageObjectNumbers.Count; index++) {
            MaterializeInheritedPageValues(pageObjectNumbers[index], objects);
        }

        // Linearized pages must carry their inherited values directly. Keep ancestors intact
        // until every page has inherited from them, then remove the page-tree attributes.
        foreach (int objectNumber in pageTreeObjectNumbers) {
            if (objects[objectNumber].Value is not PdfDictionary pageTree) continue;
            foreach (string key in InheritedPageKeys) pageTree.Items.Remove(key);
        }

        var reachableByPage = new List<List<int>>(pageObjectNumbers.Count);
        var reachableSets = new List<HashSet<int>>(pageObjectNumbers.Count);
        var documentObjects = new List<int> { catalogObjectNumber };
        var documentObjectSet = new HashSet<int>();
        foreach (string key in DocumentOpenKeys) Collect(catalog, key, documentObjectSet, documentObjects);
        var outlineObjects = new List<int>();
        var outlineObjectSet = new HashSet<int>(documentObjectSet);
        Collect(catalog, "Outlines", outlineObjectSet, outlineObjects);
        for (int index = 0; index < pageObjectNumbers.Count; index++) {
            int pageObjectNumber = pageObjectNumbers[index];
            var ordered = new List<int> { pageObjectNumber };
            var seen = new HashSet<int> { pageObjectNumber };
            CollectPageReachableObjects(
                objects[pageObjectNumber].Value,
                objects,
                pageObjectSet,
                pageTreeObjectNumbers,
                catalogObjectNumber,
                seen,
                ordered,
                isPage: true);
            reachableByPage.Add(ordered);
            reachableSets.Add(seen);
        }

        foreach (List<int> reachable in reachableByPage) reachable.RemoveAll(documentObjectSet.Contains);
        foreach (HashSet<int> reachable in reachableSets) reachable.ExceptWith(documentObjectSet);
        var firstPageSet = new HashSet<int>(reachableSets[0]);
        var nonFirstReferenceCounts = new Dictionary<int, int>();
        for (int pageIndex = 1; pageIndex < reachableSets.Count; pageIndex++) {
            foreach (int objectNumber in reachableSets[pageIndex]) {
                if (objectNumber == pageObjectNumbers[pageIndex] || firstPageSet.Contains(objectNumber) ||
                    pageObjectSet.Contains(objectNumber) || pageTreeObjectNumbers.Contains(objectNumber) ||
                    objectNumber == catalogObjectNumber) continue;
                nonFirstReferenceCounts.TryGetValue(objectNumber, out int count);
                nonFirstReferenceCounts[objectNumber] = count + 1;
            }
        }

        var sharedObjectSet = new HashSet<int>(nonFirstReferenceCounts.Where(static entry => entry.Value > 1).Select(static entry => entry.Key));
        var assigned = new HashSet<int>(firstPageSet) { catalogObjectNumber };
        assigned.UnionWith(documentObjectSet);
        var pageGroups = new List<IReadOnlyList<int>>(pageObjectNumbers.Count) { reachableByPage[0].AsReadOnly() };
        for (int pageIndex = 1; pageIndex < reachableByPage.Count; pageIndex++) {
            int pageObjectNumber = pageObjectNumbers[pageIndex];
            var group = new List<int> { pageObjectNumber };
            assigned.Add(pageObjectNumber);
            foreach (int objectNumber in reachableByPage[pageIndex]) {
                if (objectNumber == pageObjectNumber || firstPageSet.Contains(objectNumber) || sharedObjectSet.Contains(objectNumber) ||
                    pageObjectSet.Contains(objectNumber) || pageTreeObjectNumbers.Contains(objectNumber) || objectNumber == catalogObjectNumber ||
                    assigned.Contains(objectNumber)) continue;
                group.Add(objectNumber);
                assigned.Add(objectNumber);
            }

            pageGroups.Add(group.AsReadOnly());
        }

        var sharedObjects = new List<int>();
        for (int pageIndex = 1; pageIndex < reachableByPage.Count; pageIndex++) {
            foreach (int objectNumber in reachableByPage[pageIndex]) {
                if (!sharedObjectSet.Contains(objectNumber) || assigned.Contains(objectNumber)) continue;
                sharedObjects.Add(objectNumber);
                assigned.Add(objectNumber);
            }
        }

        outlineObjects.RemoveAll(assigned.Contains);
        assigned.UnionWith(outlineObjects);
        // A document that opens with its bookmarks shown needs them with the first page (F.3.6).
        int firstPageOutlineCount = 0;
        if (catalog.Items.TryGetValue("PageMode", out PdfObject? pageMode) &&
            PdfObjectLookup.Resolve(objects, pageMode) is PdfName { Name: "UseOutlines" }) {
            firstPageOutlineCount = outlineObjects.Count;
            pageGroups[0] = reachableByPage[0].Concat(outlineObjects).ToList().AsReadOnly();
            outlineObjects.Clear();
        }
        var remainingObjects = objects.Keys
            .Where(objectNumber => !assigned.Contains(objectNumber) && objectNumber != catalogObjectNumber)
            .OrderBy(static objectNumber => objectNumber)
            .ToList();

        return new PdfLinearizationPlan(
            catalogObjectNumber,
            pageObjectNumbers.AsReadOnly(),
            pageGroups.AsReadOnly(),
            reachableSets.AsReadOnly(),
            sharedObjects.AsReadOnly(),
            remainingObjects.AsReadOnly(),
            documentObjects.AsReadOnly(),
            outlineObjects.AsReadOnly(),
            firstPageOutlineCount);

        void Collect(PdfDictionary source, string key, HashSet<int> seen, List<int> ordered) {
            if (!source.Items.TryGetValue(key, out PdfObject? value)) return;
            CollectPageReachableObjects(value, objects, pageObjectSet, pageTreeObjectNumbers, catalogObjectNumber, seen, ordered);
        }
    }

    private static void CollectPages(
        PdfObject value,
        Dictionary<int, PdfIndirectObject> objects,
        List<int> pageObjectNumbers,
        HashSet<int> pageTreeObjectNumbers,
        HashSet<int> visited) {
        var pending = new Stack<PdfObject>();
        pending.Push(value);
        while (pending.Count > 0) {
            if (pending.Pop() is not PdfReference reference || !objects.TryGetValue(reference.ObjectNumber, out PdfIndirectObject? indirect) || !visited.Add(reference.ObjectNumber)) continue;
            if (indirect.Value is not PdfDictionary dictionary) continue;

            string? type = dictionary.Get<PdfName>("Type")?.Name;
            if (string.Equals(type, "Page", StringComparison.Ordinal)) {
                pageObjectNumbers.Add(reference.ObjectNumber);
                continue;
            }

            if (!string.Equals(type, "Pages", StringComparison.Ordinal) && !dictionary.Items.ContainsKey("Kids")) continue;
            pageTreeObjectNumbers.Add(reference.ObjectNumber);
            if (!dictionary.Items.TryGetValue("Kids", out PdfObject? kidsObject) || PdfObjectLookup.Resolve(objects, kidsObject) is not PdfArray kids) continue;
            for (int index = kids.Items.Count - 1; index >= 0; index--) pending.Push(kids.Items[index]);
        }
    }

    private static void MaterializeInheritedPageValues(int pageObjectNumber, Dictionary<int, PdfIndirectObject> objects) {
        if (!objects.TryGetValue(pageObjectNumber, out PdfIndirectObject? pageObject) || pageObject.Value is not PdfDictionary page) return;
        PdfDictionary? ancestor = ResolveParent(page, objects);
        var visitedParents = new HashSet<PdfDictionary>();
        while (ancestor != null && visitedParents.Add(ancestor)) {
            for (int index = 0; index < InheritedPageKeys.Length; index++) {
                string key = InheritedPageKeys[index];
                if (!page.Items.ContainsKey(key) && ancestor.Items.TryGetValue(key, out PdfObject? value)) page.Items[key] = value;
            }

            ancestor = ResolveParent(ancestor, objects);
        }
    }

    private static PdfDictionary? ResolveParent(PdfDictionary dictionary, Dictionary<int, PdfIndirectObject> objects) {
        if (!dictionary.Items.TryGetValue("Parent", out PdfObject? parent)) return null;
        return PdfObjectLookup.Resolve(objects, parent) as PdfDictionary;
    }

    private static void CollectPageReachableObjects(
        PdfObject value,
        Dictionary<int, PdfIndirectObject> objects,
        HashSet<int> pageObjectNumbers,
        HashSet<int> pageTreeObjectNumbers,
        int catalogObjectNumber,
        HashSet<int> seen,
        List<int> ordered,
        bool isPage = false) {
        // Bookmarks form one chain through /Next, often longer than the call stack allows, so the walk uses its own stack.
        // Children are pushed in reverse, which visits the objects in document order.
        var pending = new Stack<PdfObject>();
        var children = new List<PdfObject>();
        pending.Push(value);
        while (pending.Count > 0) {
            PdfObject current = pending.Pop();
            children.Clear();
            switch (current) {
                case PdfReference reference:
                    int objectNumber = reference.ObjectNumber;
                    if (objectNumber == catalogObjectNumber || pageTreeObjectNumbers.Contains(objectNumber) || pageObjectNumbers.Contains(objectNumber) ||
                        !objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect) || !seen.Add(objectNumber)) break;
                    ordered.Add(objectNumber);
                    children.Add(indirect.Value);
                    break;
                case PdfArray array:
                    children.AddRange(array.Items);
                    break;
                case PdfDictionary or PdfStream:
                    PdfDictionary dictionary = current as PdfDictionary ?? ((PdfStream)current).Dictionary;
                    foreach (KeyValuePair<string, PdfObject> entry in dictionary.Items) {
                        if (isPage && ReferenceEquals(current, value) && entry.Key is ("Parent" or "Thumb")) continue;
                        // Stream lengths are written as direct numbers, so a separate length object is not part of the page.
                        if (current is PdfStream && entry.Key == "Length") continue;
                        children.Add(entry.Value);
                    }
                    break;
            }
            for (int index = children.Count - 1; index >= 0; index--) pending.Push(children[index]);
        }
    }
}

internal sealed class PdfLinearizationPlan {
    internal PdfLinearizationPlan(
        int catalogObjectNumber,
        IReadOnlyList<int> pageObjectNumbers,
        IReadOnlyList<IReadOnlyList<int>> pageGroups,
        IReadOnlyList<HashSet<int>> reachableByPage,
        IReadOnlyList<int> sharedObjects,
        IReadOnlyList<int> remainingObjects,
        IReadOnlyList<int> documentObjects,
        IReadOnlyList<int> outlineObjects,
        int firstPageOutlineCount) {
        FirstPageOutlineCount = firstPageOutlineCount;
        DocumentObjects = documentObjects;
        OutlineObjects = outlineObjects;
        CatalogObjectNumber = catalogObjectNumber;
        PageObjectNumbers = pageObjectNumbers;
        PageGroups = pageGroups;
        ReachableByPage = reachableByPage;
        SharedObjects = sharedObjects;
        RemainingObjects = remainingObjects;
    }

    internal int CatalogObjectNumber { get; }
    /// <summary>The catalog, then the other objects a viewer needs to open the document.</summary>
    internal IReadOnlyList<int> DocumentObjects { get; }
    /// <summary>The objects only the bookmarks use, kept together so the outline hint table can describe them.</summary>
    internal IReadOnlyList<int> OutlineObjects { get; }
    /// <summary>How many objects at the end of the first page's group are bookmarks instead.</summary>
    internal int FirstPageOutlineCount { get; }
    internal IReadOnlyList<int> PageObjectNumbers { get; }
    internal IReadOnlyList<IReadOnlyList<int>> PageGroups { get; }
    internal IReadOnlyList<HashSet<int>> ReachableByPage { get; }
    internal IReadOnlyList<int> SharedObjects { get; }
    internal IReadOnlyList<int> RemainingObjects { get; }
}
