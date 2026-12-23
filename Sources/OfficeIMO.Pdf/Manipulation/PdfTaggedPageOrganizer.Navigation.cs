namespace OfficeIMO.Pdf;

internal static partial class PdfTaggedPageOrganizer {
    /// <summary>
    /// Returns the destination names, keyed by <see cref="PdfPageExtractor.DestinationNameKey"/>, whose definition goes to a
    /// removed page. Names that cannot be resolved, or that are defined in a name tree this writer cannot traverse, are
    /// not included: they are kept as found.
    /// </summary>
    internal static HashSet<string> CollectRemovedDestinationNames(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog,
        HashSet<int> removedPages, CancellationToken token) {
        var survives = new Dictionary<string, bool>(StringComparer.Ordinal);
        if (removedPages.Count == 0) return new HashSet<string>(StringComparer.Ordinal);
        if (catalog.Items.TryGetValue("Dests", out var directValue) && PdfObjectLookup.Resolve(objects, directValue) is PdfDictionary direct)
            foreach (var pair in direct.Items) Record(PdfPageExtractor.DestinationNameKey(pair.Key, isNameObject: true), pair.Value);
        if (TryGetDestinationNameTree(objects, catalog, out _, out var tree)) {
            var pairs = new List<(PdfStringObj Name, PdfObject Value)>();
            if (TryCollectNameTreePairs(objects, tree, pairs, token))
                foreach (var pair in pairs) Record(PdfPageExtractor.DestinationNameKey(pair.Name.Value, isNameObject: false), pair.Value);
        }
        return new HashSet<string>(survives.Where(static pair => !pair.Value).Select(static pair => pair.Key), StringComparer.Ordinal);

        void Record(string name, PdfObject value) {
            token.ThrowIfCancellationRequested();
            bool kept = !TargetsRemovedPage(objects, value, removedPages, token);
            survives[name] = survives.TryGetValue(name, out bool previous) ? previous || kept : kept;
        }
    }

    /// <summary>
    /// Updates the catalog's navigation for the pages that stay. Returns the objects that should leave the output with a removed
    /// page, bookmark or name-tree branch and still go to a removed page, which matters only if something else keeps them.
    /// </summary>
    private static HashSet<int> ApplyNavigation(Dictionary<int, PdfIndirectObject> objects, int sourceObjectCount, PdfDictionary catalog,
        PdfObject? pageLabels, HashSet<int> pageActionOwners, HashSet<int> removedPages, HashSet<string> removedNames,
        HashSet<int> removedAnnotations, ICollection<string>? report, CancellationToken token) {
        if (pageLabels is null) catalog.Items.Remove("PageLabels"); else catalog.Items["PageLabels"] = pageLabels;
        // Reordering preserves destinations and arbitrary actions verbatim. Only removal needs pruning.
        var leaving = new HashSet<int>();
        if (removedPages.Count == 0) return leaving;
        PruneNamedDestinations(objects, catalog, removedPages, leaving, report, token);

        // A destination is kept unless it provably goes to a removed page; unresolved and non-page destinations stay as found.
        bool Exists(PdfObject destination) {
            HashSet<PdfObject>? seen = null;
            while (true) {
                token.ThrowIfCancellationRequested();
                var resolved = PdfObjectLookup.ResolveReadOnly(objects, destination);
                if (resolved is PdfDictionary dictionary && dictionary.Items.TryGetValue("D", out var inner)) {
                    if (!(seen ??= new HashSet<PdfObject>()).Add(destination)) throw new InvalidOperationException("Page organization found a cyclic destination.");
                    destination = inner; continue;
                }
                if (resolved is PdfArray array) return array.Items.Count == 0 || array.Items[0] is not PdfReference page || !removedPages.Contains(page.ObjectNumber);
                string? key = resolved is PdfName pdfName ? PdfPageExtractor.DestinationNameKey(pdfName.Name, isNameObject: true)
                    : resolved is PdfStringObj text ? PdfPageExtractor.DestinationNameKey(text.Value, isNameObject: false) : null;
                return key == null || !removedNames.Contains(key);
            }
        }

        var visitedOutlines = new HashSet<int>();
        var droppedOutlines = new HashSet<int>();
        if (catalog.Items.TryGetValue("Outlines", out var outlinesValue) && PdfObjectLookup.Resolve(objects, outlinesValue) is PdfDictionary outlines) {
            int count = PruneSiblings(outlines, outlinesValue);
            if (count == 0) outlines.Items.Remove("Count"); else outlines.Items["Count"] = new PdfNumber(count);
            if (!outlines.Items.ContainsKey("First")) { catalog.Items.Remove("Outlines");
                if (catalog.Get<PdfName>("PageMode")?.Name == "UseOutlines") catalog.Items.Remove("PageMode"); }
        }
        int PruneSiblings(PdfDictionary parent, PdfObject parentReference) {
            var retained = new List<(PdfReference Reference, PdfDictionary Dictionary, int Visible)>();
            PdfObject? next = parent.Items.TryGetValue("First", out var first) ? first : null;
            while (next != null) {
                token.ThrowIfCancellationRequested();
                if (next is not PdfReference reference || !visitedOutlines.Add(reference.ObjectNumber) ||
                    PdfObjectLookup.ResolveReadOnly(objects, reference) is not PdfDictionary item)
                    throw new InvalidOperationException("Page organization requires an unambiguous outline tree.");
                next = item.Items.TryGetValue("Next", out var sibling) ? sibling : null;
                int children = PruneSiblings(item, reference);
                bool removedDestination = item.Items.TryGetValue("Dest", out var destination) && !Exists(destination), removedAction = false;
                if (item.Items.TryGetValue("A", out var action) && PdfObjectLookup.ResolveReadOnly(objects, action) is PdfDictionary actionDictionary &&
                    actionDictionary.Get<PdfName>("S")?.Name == "GoTo" && actionDictionary.Items.TryGetValue("D", out var target) && !Exists(target)) {
                    if (actionDictionary.Items.ContainsKey("Next"))
                        throw new InvalidOperationException("A removed bookmark destination has a chained action that cannot be pruned safely.");
                    removedAction = true;
                }
                bool removed = removedDestination || removedAction;
                string title = item.Get<PdfStringObj>("Title")?.Value ?? string.Empty;
                if (removed && children == 0) {
                    droppedOutlines.Add(reference.ObjectNumber);
                    report?.Add(PdfPageNavigationReport.BookmarkRemoved(title));
                    continue;
                }
                // Only the items that stay are edited, so the others are never copied.
                var node = (PdfDictionary)objects[reference.ObjectNumber].Value;
                if (removedDestination) node.Items.Remove("Dest");
                if (removedAction) node.Items.Remove("A");
                if (removed) report?.Add(PdfPageNavigationReport.BookmarkDestinationRemoved(title));
                bool open = (node.Get<PdfNumber>("Count")?.Value ?? 0) >= 0;
                if (children == 0) node.Items.Remove("Count"); else node.Items["Count"] = new PdfNumber(open ? children : -children);
                retained.Add((reference, node, 1 + (open ? children : 0)));
            }
            if (retained.Count == 0 && !parent.Items.ContainsKey("First") && !parent.Items.ContainsKey("Last")) return 0;
            if (parentReference is PdfReference owner) parent = (PdfDictionary)objects[owner.ObjectNumber].Value;
            parent.Items.Remove("First"); parent.Items.Remove("Last");
            for (int index = 0; index < retained.Count; index++) {
                var entry = retained[index]; entry.Dictionary.Items["Parent"] = parentReference;
                entry.Dictionary.Items.Remove("Prev"); entry.Dictionary.Items.Remove("Next");
                if (index > 0) entry.Dictionary.Items["Prev"] = retained[index - 1].Reference;
                if (index + 1 < retained.Count) entry.Dictionary.Items["Next"] = retained[index + 1].Reference;
            }
            if (retained.Count > 0) { parent.Items["First"] = retained[0].Reference; parent.Items["Last"] = retained[retained.Count - 1].Reference; }
            return retained.Sum(item => item.Visible);
        }

        var actionResults = new Dictionary<PdfDictionary, PdfObject?>();
        var activeActions = new HashSet<PdfDictionary>();
        // Each removed action dictionary counts once, whether it was an owner's entry or a /Next link in a chain.
        int removedActions = 0;
        bool countRemovals = true;
        PdfObject? PruneAction(PdfObject action) {
            if (PdfObjectLookup.ResolveReadOnly(objects, action) is not PdfDictionary dictionary) return action;
            // Only an action with a chain can change; the others are kept or dropped as they are.
            if (dictionary.Items.ContainsKey("Next")) dictionary = (PdfDictionary)PdfObjectLookup.Resolve(objects, action)!;
            if (actionResults.TryGetValue(dictionary, out var previous)) return previous;
            if (!activeActions.Add(dictionary)) throw new InvalidOperationException("Page organization found a cyclic action chain.");
            token.ThrowIfCancellationRequested();
            if (dictionary.Items.TryGetValue("Next", out var next)) {
                if (PdfObjectLookup.Resolve(objects, next) is PdfArray array) {
                    var kept = new PdfArray(); foreach (var item in array.Items) { var value = PruneAction(item); if (value != null) kept.Items.Add(value); }
                    if (kept.Items.Count == 0) dictionary.Items.Remove("Next"); else dictionary.Items["Next"] = kept;
                } else { var value = PruneAction(next); if (value == null) dictionary.Items.Remove("Next"); else dictionary.Items["Next"] = value; }
            }
            if (dictionary.Get<PdfName>("S")?.Name != "GoTo" || !dictionary.Items.TryGetValue("D", out var destination) || Exists(destination)) {
                activeActions.Remove(dictionary); actionResults.Add(dictionary, action); return action;
            }
            if (dictionary.Items.ContainsKey("Next")) throw new InvalidOperationException("A removed page destination has a chained action that cannot be pruned safely.");
            activeActions.Remove(dictionary); actionResults.Add(dictionary, null);
            if (countRemovals) removedActions++;
            return null;
        }
        // Copied pages and annotations have no object in the source, so they are always checked.
        foreach (var indirect in pageActionOwners.Select(number => objects[number])
            .Concat(objects.Count == sourceObjectCount ? Enumerable.Empty<PdfIndirectObject>() : objects.Values.Where(static item => !item.IsFork))) {
            token.ThrowIfCancellationRequested();
            if (removedPages.Contains(indirect.ObjectNumber) || indirect.ReadOnlyValue is not PdfDictionary dictionary) continue;
            // Objects that leave the output with a removed page or bookmark are not reported as changed.
            countRemovals = !removedAnnotations.Contains(indirect.ObjectNumber) && !droppedOutlines.Contains(indirect.ObjectNumber);
            // An object is copied only for an edit. One plain action is either kept as it is or removed.
            if (!dictionary.Items.ContainsKey("AA") && !dictionary.Items.ContainsKey("OpenAction") &&
                dictionary.Items.TryGetValue("A", out var only) && PdfObjectLookup.ResolveReadOnly(objects, only) is PdfDictionary plain && !plain.Items.ContainsKey("Next")) {
                if (PruneAction(only) != null) continue;
                if (countRemovals) ((PdfDictionary)indirect.Value).Items.Remove("A"); else leaving.Add(indirect.ObjectNumber);
                continue;
            }
            dictionary = (PdfDictionary)indirect.Value;
            foreach (string key in new[] { "A", "OpenAction" }) if (dictionary.Items.TryGetValue(key, out var action)) {
                var resolved = PdfObjectLookup.ResolveReadOnly(objects, action);
                bool openAction = ReferenceEquals(dictionary, catalog) && key == "OpenAction";
                int before = removedActions;
                PdfObject? value;
                if (resolved is PdfArray) {
                    value = Exists(action) ? action : null;
                    if (value == null && countRemovals) removedActions++;
                } else value = PruneAction(action);
                if (value == null) {
                    dictionary.Items.Remove(key);
                    // The catalog's own open action gets its own sentence; actions chained behind it are still counted.
                    if (openAction && removedActions > before) { removedActions--; report?.Add(PdfPageNavigationReport.OpenActionRemoved); }
                } else dictionary.Items[key] = value;
            }
            if (dictionary.Items.TryGetValue("AA", out var additional) && PdfObjectLookup.Resolve(objects, additional) is PdfDictionary actions)
                foreach (string key in actions.Items.Keys.ToArray()) {
                    var value = PruneAction(actions.Items[key]);
                    if (value == null) actions.Items.Remove(key); else actions.Items[key] = value;
                }
        }
        if (removedActions > 0) report?.Add(PdfPageNavigationReport.ActionsRemoved(removedActions));
        return leaving;
    }

    /// <summary>
    /// Removes named destinations that go to removed pages from the catalog's /Dests dictionary and /Names /Dests tree in
    /// place, keeping every other entry, the tree shape and its order. A tree that cannot be traversed is left as found;
    /// the surviving-reference check then refuses the output if it still reaches a removed page.
    /// </summary>
    private static void PruneNamedDestinations(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog,
        HashSet<int> removedPages, HashSet<int> leaving, ICollection<string>? report, CancellationToken token) {
        int removed = 0;
        if (catalog.Items.TryGetValue("Dests", out var directValue) && PdfObjectLookup.Resolve(objects, directValue) is PdfDictionary direct) {
            foreach (string name in direct.Items.Keys.ToArray()) {
                token.ThrowIfCancellationRequested();
                if (!TargetsRemovedPage(objects, direct.Items[name], removedPages, token)) continue;
                direct.Items.Remove(name); removed++;
            }
            if (direct.Items.Count == 0) catalog.Items.Remove("Dests");
        }

        if (TryGetDestinationNameTree(objects, catalog, out var names, out var tree) &&
            TryCollectNameTreePairs(objects, tree, new List<(PdfStringObj, PdfObject)>(), token)) {
            if (PruneNameTreeNode(tree, isRoot: true).Remaining == 0) {
                names.Items.Remove("Dests");
                if (names.Items.Count == 0) catalog.Items.Remove("Names");
            }
        }
        if (removed > 0) report?.Add(PdfPageNavigationReport.NamedDestinationsRemoved(removed));

        (int Remaining, PdfStringObj? First, PdfStringObj? Last) PruneNameTreeNode(PdfDictionary node, bool isRoot, PdfObject? value = null) {
            token.ThrowIfCancellationRequested();
            int remaining = 0; PdfStringObj? first = null, last = null; PdfArray? keptNames = null, keptKids = null;
            if (node.Items.TryGetValue("Names", out var namesValue) && PdfObjectLookup.ResolveReadOnly(objects, namesValue) is PdfArray pairs) {
                var kept = new PdfArray();
                for (int index = 0; index + 1 < pairs.Items.Count; index += 2) {
                    if (TargetsRemovedPage(objects, pairs.Items[index + 1], removedPages, token)) { removed++; continue; }
                    kept.Items.Add(pairs.Items[index]); kept.Items.Add(pairs.Items[index + 1]);
                    var key = (PdfStringObj)pairs.Items[index]; first ??= key; last = key; remaining++;
                }
                keptNames = kept;
            }
            if (node.Items.TryGetValue("Kids", out var kidsValue) && PdfObjectLookup.ResolveReadOnly(objects, kidsValue) is PdfArray kids) {
                // A child stored in the node itself is edited with it, so the node is copied before its children are read.
                if (kids.Items.Any(static kid => kid is not PdfReference)) {
                    if (value is PdfReference owner) node = (PdfDictionary)objects[owner.ObjectNumber].Value;
                    kids = (PdfArray)PdfObjectLookup.Resolve(objects, node.Items["Kids"])!;
                }
                var kept = new PdfArray();
                foreach (var kid in kids.Items) {
                    var child = PruneNameTreeNode((PdfDictionary)PdfObjectLookup.ResolveReadOnly(objects, kid)!, isRoot: false, kid);
                    if (child.Remaining == 0) continue;
                    kept.Items.Add(kid); first ??= child.First; last = child.Last; remaining += child.Remaining;
                }
                keptKids = kept;
            }
            if (!isRoot && remaining == 0) {
                if (value is PdfReference dropped) leaving.Add(dropped.ObjectNumber);
                return (0, null, null);
            }
            if (value is PdfReference reference) node = (PdfDictionary)objects[reference.ObjectNumber].Value;
            if (keptNames is not null) node.Items["Names"] = keptNames;
            if (keptKids is not null) node.Items["Kids"] = keptKids;
            if (!isRoot && node.Items.ContainsKey("Limits")) {
                var limits = new PdfArray(); limits.Items.Add(first!); limits.Items.Add(last!); node.Items["Limits"] = limits;
            }
            return (remaining, first, last);
        }
    }

    private static bool TryGetDestinationNameTree(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog,
        out PdfDictionary names, out PdfDictionary tree) {
        names = null!; tree = null!;
        if (!catalog.Items.TryGetValue("Names", out var namesValue) || PdfObjectLookup.Resolve(objects, namesValue) is not PdfDictionary namesDictionary ||
            !namesDictionary.Items.TryGetValue("Dests", out var treeValue) || PdfObjectLookup.Resolve(objects, treeValue) is not PdfDictionary treeDictionary)
            return false;
        names = namesDictionary; tree = treeDictionary;
        return true;
    }

    /// <summary>Collects name-tree pairs, returning false for a tree whose shape, depth or size cannot be traversed safely.</summary>
    private static bool TryCollectNameTreePairs(Dictionary<int, PdfIndirectObject> objects, PdfDictionary root,
        List<(PdfStringObj Name, PdfObject Value)> pairs, CancellationToken token) {
        var visited = new HashSet<PdfDictionary>();
        int nodes = 0;
        return Visit(root, 0);

        bool Visit(PdfDictionary node, int depth) {
            token.ThrowIfCancellationRequested();
            if (depth > PdfReadLimits.DefaultMaxNameTreeDepth || ++nodes > PdfReadLimits.DefaultMaxNameTreeNodes || !visited.Add(node)) return false;
            bool hasNames = node.Items.TryGetValue("Names", out var namesValue);
            bool hasKids = node.Items.TryGetValue("Kids", out var kidsValue);
            if (hasNames) {
                if (PdfObjectLookup.ResolveReadOnly(objects, namesValue) is not PdfArray array || array.Items.Count % 2 != 0) return false;
                for (int index = 0; index < array.Items.Count; index += 2) {
                    if (array.Items[index] is not PdfStringObj name) return false;
                    pairs.Add((name, array.Items[index + 1]));
                }
            }
            if (hasKids) {
                if (PdfObjectLookup.ResolveReadOnly(objects, kidsValue) is not PdfArray kids) return false;
                foreach (var kid in kids.Items)
                    if (PdfObjectLookup.ResolveReadOnly(objects, kid) is not PdfDictionary child || !Visit(child, depth + 1)) return false;
            }
            return hasNames || hasKids;
        }
    }

    private static bool TargetsRemovedPage(Dictionary<int, PdfIndirectObject> objects, PdfObject destination, HashSet<int> removedPages,
        CancellationToken token) {
        HashSet<PdfObject>? seen = null;
        PdfObject? current = destination;
        while (current is not null) {
            token.ThrowIfCancellationRequested();
            var resolved = PdfObjectLookup.ResolveReadOnly(objects, current);
            if (resolved is PdfDictionary dictionary) {
                if (!(seen ??= new HashSet<PdfObject>()).Add(current)) return false;
                current = dictionary.Items.TryGetValue("D", out var inner) ? inner : null; continue;
            }
            return resolved is PdfArray array && array.Items.Count > 0 && array.Items[0] is PdfReference page && removedPages.Contains(page.ObjectNumber);
        }
        return false;
    }
}
