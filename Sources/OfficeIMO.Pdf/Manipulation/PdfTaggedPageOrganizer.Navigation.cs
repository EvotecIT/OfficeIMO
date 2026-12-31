namespace OfficeIMO.Pdf;

internal static partial class PdfTaggedPageOrganizer {
    /// <summary>
    /// Updates the catalog's navigation for the pages that stay. Returns a check for objects that should leave the output with a
    /// removed page, bookmark or name-tree branch and still go to a removed page, which matters only if something else keeps them.
    /// </summary>
    private static Func<int, bool> ApplyNavigation(Dictionary<int, PdfIndirectObject> objects, int sourceObjectCount, PdfDictionary catalog,
        PdfObject? pageLabels, NavigationIndex index, ICollection<string>? report, CancellationToken token) {
        if (pageLabels is null) catalog.Items.Remove("PageLabels"); else catalog.Items["PageLabels"] = pageLabels;
        // Reordering preserves destinations and arbitrary actions verbatim. Only removal needs pruning.
        var leaving = new HashSet<int>();
        HashSet<int> removedPages = index.RemovedPages, removedAnnotations = index.RemovedAnnotations;
        if (removedPages.Count == 0) return static _ => false;
        PruneNamedDestinations(objects, catalog, index, report, token);

        // A destination is kept unless it provably goes to a removed page; unresolved and non-page destinations stay as found.
        bool Exists(PdfObject destination) => !index.IsRemoved(ResolveDestination(objects, destination, token));

        var droppedOutlines = new HashSet<int>();
        if (catalog.Items.TryGetValue("Outlines", out var outlinesValue) && PdfObjectLookup.Resolve(objects, outlinesValue) is PdfDictionary outlines) {
            int count = PruneSiblings(index.GetOutline(outlines, token), outlinesValue, outlines);
            if (count == 0) { outlines.Items.Remove("First"); outlines.Items.Remove("Last"); outlines.Items.Remove("Count"); } else outlines.Items["Count"] = new PdfNumber(count);
            if (!outlines.Items.ContainsKey("First")) { catalog.Items.Remove("Outlines");
                if (catalog.Get<PdfName>("PageMode")?.Name == "UseOutlines") catalog.Items.Remove("PageMode"); }
        }
        // Returns the number of visible bookmarks that stay below the parent, which is edited only when there are any.
        int PruneSiblings(List<OutlineNode> siblings, PdfObject parentReference, PdfDictionary? parent) {
            var retained = new List<(PdfReference Reference, PdfDictionary Dictionary, int Visible)>();
            foreach (var item in siblings) {
                token.ThrowIfCancellationRequested();
                var reference = item.Reference;
                int children = item.Children is null ? 0 : PruneSiblings(item.Children, reference, parent: null);
                bool removedDestination = item.Destination is { } destination && index.IsRemoved(destination);
                bool removedAction = item.Action is { } target && index.IsRemoved(target);
                if (removedAction && item.HasChainedAction)
                    throw new InvalidOperationException("A removed bookmark destination has a chained action that cannot be pruned safely.");
                bool removed = removedDestination || removedAction;
                if (removed && children == 0) {
                    droppedOutlines.Add(reference.ObjectNumber);
                    report?.Add(item.RemovedSentence);
                    continue;
                }
                // Only the items that stay are edited, so the others are never copied.
                var node = (PdfDictionary)objects[reference.ObjectNumber].Value;
                if (children == 0) { node.Items.Remove("First"); node.Items.Remove("Last"); }
                if (removedDestination) node.Items.Remove("Dest");
                if (removedAction) node.Items.Remove("A");
                if (removed) report?.Add(PdfPageNavigationReport.BookmarkDestinationRemoved(item.Title));
                bool open = (node.Get<PdfNumber>("Count")?.Value ?? 0) >= 0;
                if (children == 0) node.Items.Remove("Count"); else node.Items["Count"] = new PdfNumber(open ? children : -children);
                retained.Add((reference, node, 1 + (open ? children : 0)));
            }
            if (retained.Count == 0) return 0;
            parent ??= (PdfDictionary)objects[((PdfReference)parentReference).ObjectNumber].Value;
            parent.Items.Remove("First"); parent.Items.Remove("Last");
            for (int position = 0; position < retained.Count; position++) {
                var entry = retained[position]; entry.Dictionary.Items["Parent"] = parentReference;
                entry.Dictionary.Items.Remove("Prev"); entry.Dictionary.Items.Remove("Next");
                if (position > 0) entry.Dictionary.Items["Prev"] = retained[position - 1].Reference;
                if (position + 1 < retained.Count) entry.Dictionary.Items["Next"] = retained[position + 1].Reference;
            }
            parent.Items["First"] = retained[0].Reference; parent.Items["Last"] = retained[retained.Count - 1].Reference;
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
        foreach (var indirect in index.GetActionOwners(token).Select(number => objects[number])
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
        return number => leaving.Contains(number) || index.IsLeaving(number, droppedOutlines);
    }

    /// <summary>
    /// Removes named destinations that go to removed pages from the catalog's /Dests dictionary and /Names /Dests tree in
    /// place, keeping every other entry, the tree shape and its order. A tree that cannot be traversed is left as found;
    /// the surviving-reference check then refuses the output if it still reaches a removed page.
    /// </summary>
    private static void PruneNamedDestinations(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog,
        NavigationIndex index, ICollection<string>? report, CancellationToken token) {
        int removed = 0;
        if (catalog.Items.TryGetValue("Dests", out var directValue) && PdfObjectLookup.Resolve(objects, directValue) is PdfDictionary direct) {
            foreach (string name in direct.Items.Keys.ToArray()) {
                token.ThrowIfCancellationRequested();
                if (FindDefinitionPage(objects, direct.Items[name], token) is not int page || !index.RemovedPages.Contains(page)) continue;
                direct.Items.Remove(name); removed++;
            }
            if (direct.Items.Count == 0) catalog.Items.Remove("Dests");
        }

        if (index.NameTree is { } root && TryGetDestinationNameTree(objects, catalog, out var names, out var tree)) {
            removed += index.RemovedTreeNames;
            PruneNode(root, tree);
            if (root.Kept == 0) {
                names.Items.Remove("Dests");
                if (names.Items.Count == 0) catalog.Items.Remove("Names");
            }
        }
        if (removed > 0) report?.Add(PdfPageNavigationReport.NamedDestinationsRemoved(removed));

        // Only the branches that keep a name are edited, so the others are never copied.
        (PdfStringObj? First, PdfStringObj? Last) PruneNode(NameTreeNode node, PdfDictionary dictionary) {
            token.ThrowIfCancellationRequested();
            PdfStringObj? first = null, last = null;
            if (node.Names is not null) {
                var kept = new PdfArray();
                foreach (var entry in node.Names) {
                    if (entry.Page is int page && index.RemovedPages.Contains(page)) continue;
                    kept.Items.Add(entry.Name); kept.Items.Add(entry.Value); first ??= entry.Name; last = entry.Name;
                }
                dictionary.Items["Names"] = kept;
            }
            if (node.Kids is not null) {
                // A child stored in the node itself was copied with it, so the children are read from the copy.
                var kids = (PdfArray)PdfObjectLookup.Resolve(objects, dictionary.Items["Kids"])!;
                var kept = new PdfArray();
                for (int position = 0; position < node.Kids.Count; position++) {
                    if (node.Kids[position].Kept == 0) continue;
                    var kid = kids.Items[position];
                    var child = PruneNode(node.Kids[position], (PdfDictionary)PdfObjectLookup.Resolve(objects, kid)!);
                    kept.Items.Add(kid); first ??= child.First; last = child.Last;
                }
                dictionary.Items["Kids"] = kept;
            }
            if (node.Parent is not null && dictionary.Items.ContainsKey("Limits")) {
                var limits = new PdfArray(); limits.Items.Add(first!); limits.Items.Add(last!); dictionary.Items["Limits"] = limits;
            }
            return (first, last);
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
}
