namespace OfficeIMO.Pdf;

internal static class PdfSemanticRepairDiagnostics {
    internal static IReadOnlyList<PdfRepairDiagnostic> AnalyzeAndRepair(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary? catalog,
        IReadOnlyList<PdfReadPage> pages,
        PdfLoadOptions options,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var diagnostics = new List<PdfRepairDiagnostic>();
        if (catalog is null) return diagnostics;
        PdfDictionary? pagesRoot = ResolveDictionary(objects, catalog.Items.TryGetValue("Pages", out PdfObject? pagesObject) ? pagesObject : null);
        if (pagesRoot is null) {
            AddDefect(options, diagnostics, "broken-page-tree-root", "The catalog /Pages reference does not resolve to a page-tree dictionary; lenient loading used bounded page-object discovery.", null, recovered: pages.Count > 0);
        } else {
            RepairPageTree(objects, pagesRoot, pages, options, diagnostics, cancellationToken);
        }

        ValidateNameTrees(objects, catalog, pages, options, diagnostics, cancellationToken);
        return diagnostics.AsReadOnly();
    }

    /// <summary>
    /// Reports unreachable semantic objects. This walks every reachable reference and never changes the
    /// object graph, so a document runs it only when its repair report is read, after the load-time repairs.
    /// </summary>
    internal static IReadOnlyList<PdfRepairDiagnostic> AnalyzeOrphanedSemanticObjects(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary? catalog,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var diagnostics = new List<PdfRepairDiagnostic>();
        if (catalog is null) return diagnostics;
        DiagnoseOrphanedSemanticObjects(objects, catalog, diagnostics, cancellationToken);
        return diagnostics;
    }

    private static void RepairPageTree(Dictionary<int, PdfIndirectObject> objects, PdfDictionary root, IReadOnlyList<PdfReadPage> pages, PdfLoadOptions options, List<PdfRepairDiagnostic> diagnostics, System.Threading.CancellationToken cancellationToken) {
        double? declared = ReadPageCount(objects, root);
        if (declared != pages.Count) {
            AddDefect(options, diagnostics, "incorrect-page-tree-count", "The page-tree root declares " + (declared.HasValue ? "/Count " + declared.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) : "no readable /Count") + " but traversal found " + pages.Count + " page(s); lenient loading rebuilt /Count from reachable leaves.", FindObjectNumber(objects, root, cancellationToken), recovered: true);
            root.Items["Count"] = new PdfNumber(pages.Count);
        }

        if (ResolveArray(objects, root.Items.TryGetValue("Kids", out PdfObject? kidsObject) ? kidsObject : null) is not PdfArray kids) {
            AddDefect(options, diagnostics, "missing-page-tree-kids", "The page-tree root has no readable /Kids array; lenient loading retained pages recovered through parent-chain discovery.", FindObjectNumber(objects, root, cancellationToken), recovered: pages.Count > 0)
                .SetMissingPages(declared, pages.Count);
            return;
        }

        var visited = new HashSet<PdfDictionary>();
        var incomplete = new List<(PdfDictionary Node, double? Declared, PdfRepairDiagnostic Diagnostic)>();
        Dictionary<PdfDictionary, (int Pages, int LastPage)>? found = null;
        RepairPageNode(objects, root, kids, declared, pages, options, diagnostics, visited, incomplete, ref found, 1, cancellationToken);
        if (incomplete.Count == 0) return;
        // The walk restored missing /Parent references, so the pages are counted again.
        found = CountPagesByBranch(objects, pages, options, cancellationToken);
        foreach ((PdfDictionary node, double? nodeDeclared, PdfRepairDiagnostic diagnostic) in incomplete)
            diagnostic.SetMissingPages(nodeDeclared, ReferenceEquals(node, root) ? pages.Count : found.TryGetValue(node, out var count) ? count.Pages : 0);
    }

    private static double? ReadPageCount(Dictionary<int, PdfIndirectObject> objects, PdfDictionary node) =>
        (node.Items.TryGetValue("Count", out PdfObject? count) ? PdfObjectLookup.Resolve(objects, count) as PdfNumber : null)?.Value;

    /// <summary>Counts the pages that were read below each page-tree node, following their /Parent references.</summary>
    private static Dictionary<PdfDictionary, (int Pages, int LastPage)> CountPagesByBranch(Dictionary<int, PdfIndirectObject> objects, IReadOnlyList<PdfReadPage> pages, PdfLoadOptions options, System.Threading.CancellationToken cancellationToken) {
        var counts = new Dictionary<PdfDictionary, (int Pages, int LastPage)>();
        for (int index = 0; index < pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfDictionary? node = objects.TryGetValue(pages[index].ObjectNumber, out PdfIndirectObject? page) ? page.Value as PdfDictionary : null;
            for (int depth = 0; node is not null && depth < options.Limits.MaxPageTreeDepth; depth++) {
                node = ResolveDictionary(objects, node.Items.TryGetValue("Parent", out PdfObject? parent) ? parent : null);
                if (node is null) break;
                (int Pages, int LastPage) count = counts.TryGetValue(node, out var known) ? known : (0, -1);
                if (count.LastPage == index) break; // The /Parent references form a loop.
                counts[node] = (count.Pages + 1, index);
            }
        }
        return counts;
    }

    private static void RepairPageNode(Dictionary<int, PdfIndirectObject> objects, PdfDictionary parent, PdfArray kids, double? declared, IReadOnlyList<PdfReadPage> pages, PdfLoadOptions options, List<PdfRepairDiagnostic> diagnostics, HashSet<PdfDictionary> visited,
        List<(PdfDictionary Node, double? Declared, PdfRepairDiagnostic Diagnostic)> incomplete, ref Dictionary<PdfDictionary, (int Pages, int LastPage)>? found, int depth, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > options.Limits.MaxPageTreeDepth || !visited.Add(parent)) return;
        PdfRepairDiagnostic? unusable = null;
        for (int index = kids.Items.Count - 1; index >= 0; index--) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfObject kidObject = kids.Items[index];
            // A leaf page that is not built yet needs no repair when its scanned /Parent already names this node.
            if (IsUnbuiltLeafPageOf(objects, kidObject, parent)) continue;
            PdfDictionary? kid = ResolveDictionary(objects, kidObject);
            if (kid is null) {
                int? objectNumber = kidObject is PdfReference reference ? reference.ObjectNumber : null;
                unusable = AddDefect(options, diagnostics, "invalid-page-tree-kid", "A page-tree /Kids entry does not resolve to a dictionary; lenient loading removed the unusable entry.", objectNumber, recovered: true);
                kids.Items.RemoveAt(index);
                continue;
            }

            if (!kid.Items.TryGetValue("Parent", out PdfObject? currentParent) || !ResolvesTo(objects, currentParent, parent)) {
                int parentObjectNumber = FindObjectNumber(objects, parent, cancellationToken);
                if (parentObjectNumber > 0) {
                    kid.Items["Parent"] = new PdfReference(parentObjectNumber, objects[parentObjectNumber].Generation);
                    AddDefect(options, diagnostics, "broken-page-parent", "A page-tree child had a missing or incorrect /Parent reference; lenient loading restored the containing page-tree node.", FindObjectNumber(objects, kid, cancellationToken), recovered: true);
                }
            }

            if (ResolveArray(objects, kid.Items.TryGetValue("Kids", out PdfObject? nestedKidsObject) ? nestedKidsObject : null) is PdfArray nestedKids) {
                RepairPageNode(objects, kid, nestedKids, ReadPageCount(objects, kid), pages, options, diagnostics, visited, incomplete, ref found, depth + 1, cancellationToken);
            } else if (kid.Get<PdfName>("Type")?.Name == "Pages") {
                double? branchDeclared = ReadPageCount(objects, kid);
                if (branchDeclared <= 0) continue; // An empty branch loses nothing.
                // Pages without a way down to them can still have been found through their /Parent references.
                found ??= CountPagesByBranch(objects, pages, options, cancellationToken);
                int branchPages = found.TryGetValue(kid, out var count) ? count.Pages : 0;
                AddDefect(options, diagnostics, "missing-page-tree-kids", branchPages > 0
                        ? "A page-tree branch has no readable /Kids array; lenient loading retained pages recovered through parent-chain discovery."
                        : "A page-tree branch has no readable /Kids array and none of its pages were found; lenient loading removed the branch.",
                    kidObject is PdfReference branchReference ? branchReference.ObjectNumber : FindObjectNumber(objects, kid, cancellationToken), recovered: true)
                    .SetMissingPages(branchDeclared, branchPages);
                if (branchPages == 0) kids.Items.RemoveAt(index);
            }
        }
        if (unusable is not null) incomplete.Add((parent, declared, unusable));
    }

    private static void ValidateNameTrees(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog, IReadOnlyList<PdfReadPage> pages, PdfLoadOptions options, List<PdfRepairDiagnostic> diagnostics, System.Threading.CancellationToken cancellationToken) {
        PdfDictionary? names = ResolveDictionary(objects, catalog.Items.TryGetValue("Names", out PdfObject? namesObject) ? namesObject : null);
        if (names is null) return;
        foreach (KeyValuePair<string, PdfObject> entry in names.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsStandardCatalogNameTree(entry.Key)) continue;
            int traversedNameTreeNodes = 0;
            ValidateNameTreeNode(objects, entry.Value, entry.Key, new HashSet<(int ObjectNumber, int Generation)>(), options, diagnostics, 0, ref traversedNameTreeNodes, cancellationToken);
        }

        if (names.Items.TryGetValue("Dests", out PdfObject? destinations)) {
            int traversedDestinationTreeNodes = 0;
            ValidateDestinationTree(
                objects,
                destinations,
                new HashSet<(int ObjectNumber, int Generation)>(),
                new HashSet<int>(pages.Select(static page => page.ObjectNumber)),
                options,
                diagnostics,
                0,
                ref traversedDestinationTreeNodes,
                cancellationToken);
        }
    }

    private static bool IsStandardCatalogNameTree(string name) {
        return name is "Dests" or "AP" or "JavaScript" or "Pages" or "Templates" or
            "IDS" or "URLS" or "EmbeddedFiles" or "AlternatePresentations" or "Renditions";
    }

    private static void ValidateNameTreeNode(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject nodeObject,
        string treeName,
        HashSet<(int ObjectNumber, int Generation)> visited,
        PdfLoadOptions options,
        List<PdfRepairDiagnostic> diagnostics,
        int depth,
        ref int traversedNodes,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        EnsureNameTreeBudget(options.Limits, depth, traversedNodes);
        if (nodeObject is PdfReference reference) {
            if (!visited.Add((reference.ObjectNumber, reference.Generation))) return;
            EnsureNameTreeBudget(options.Limits, depth, ++traversedNodes);
        }

        PdfDictionary? node = ResolveDictionary(objects, nodeObject);
        if (node is null) { AddDefect(options, diagnostics, "invalid-name-tree-node", "The " + treeName + " name tree contains a node that does not resolve to a dictionary.", nodeObject is PdfReference missing ? missing.ObjectNumber : null, recovered: false); return; }
        PdfArray? pairs = ResolveArray(objects, node.Items.TryGetValue("Names", out PdfObject? namesObject) ? namesObject : null);
        PdfArray? kids = ResolveArray(objects, node.Items.TryGetValue("Kids", out PdfObject? kidsObject) ? kidsObject : null);
        bool hasNames = pairs is not null;
        bool hasKids = kids is not null;
        if (hasNames && hasKids) AddDefect(options, diagnostics, "mixed-name-tree-node", "The " + treeName + " name-tree node contains both /Names and /Kids and was left unchanged to avoid changing lookup semantics.", FindObjectNumber(objects, node, cancellationToken), recovered: false);
        if (hasNames && pairs!.Items.Count % 2 != 0) AddDefect(options, diagnostics, "odd-name-tree-pairs", "The " + treeName + " name-tree /Names array has an unmatched key or value and was left unchanged.", FindObjectNumber(objects, node, cancellationToken), recovered: false);
        if (hasKids) foreach (PdfObject kid in kids!.Items) ValidateNameTreeNode(objects, kid, treeName, visited, options, diagnostics, depth + 1, ref traversedNodes, cancellationToken);
    }

    private static void ValidateDestinationTree(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject nodeObject,
        HashSet<(int ObjectNumber, int Generation)> visited,
        HashSet<int> pageObjectNumbers,
        PdfLoadOptions options,
        List<PdfRepairDiagnostic> diagnostics,
        int depth,
        ref int traversedNodes,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        EnsureNameTreeBudget(options.Limits, depth, traversedNodes);
        if (nodeObject is PdfReference reference) {
            if (!visited.Add((reference.ObjectNumber, reference.Generation))) return;
            EnsureNameTreeBudget(options.Limits, depth, ++traversedNodes);
        }

        PdfDictionary? node = ResolveDictionary(objects, nodeObject); if (node is null) return;
        if (ResolveArray(objects, node.Items.TryGetValue("Names", out PdfObject? namesObject) ? namesObject : null) is PdfArray pairs) {
            for (int i = 1; i < pairs.Items.Count; i += 2) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!IsValidDestination(objects, pairs.Items[i], pageObjectNumbers)) AddDefect(options, diagnostics, "broken-named-destination", "A named destination does not resolve to a reachable page and was left unchanged for caller review.", FindObjectNumber(objects, node, cancellationToken), recovered: false);
            }
        }
        if (ResolveArray(objects, node.Items.TryGetValue("Kids", out PdfObject? kidsObject) ? kidsObject : null) is PdfArray kids) foreach (PdfObject kid in kids.Items) ValidateDestinationTree(objects, kid, visited, pageObjectNumbers, options, diagnostics, depth + 1, ref traversedNodes, cancellationToken);
    }

    private static void EnsureNameTreeBudget(PdfReadLimits limits, int depth, int traversedNodes) {
        if (depth > limits.MaxNameTreeDepth) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxNameTreeDepth), limits.MaxNameTreeDepth, depth);
        }

        if (traversedNodes > limits.MaxNameTreeNodes) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxNameTreeNodes), limits.MaxNameTreeNodes, traversedNodes);
        }
    }

    private static bool IsValidDestination(Dictionary<int, PdfIndirectObject> objects, PdfObject destinationObject, HashSet<int> pageObjectNumbers) {
        PdfObject? destination = PdfObjectLookup.Resolve(objects, destinationObject);
        if (destination is PdfDictionary dictionary && dictionary.Items.TryGetValue("D", out PdfObject? explicitDestination)) destination = PdfObjectLookup.Resolve(objects, explicitDestination);
        return destination is PdfArray array && array.Items.Count > 0 && array.Items[0] is PdfReference pageReference && pageObjectNumbers.Contains(pageReference.ObjectNumber);
    }

    private static void DiagnoseOrphanedSemanticObjects(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog, List<PdfRepairDiagnostic> diagnostics, System.Threading.CancellationToken cancellationToken) {
        int catalogNumber = FindObjectNumber(objects, catalog, cancellationToken); if (catalogNumber <= 0) return;
        HashSet<int> reachable = PdfCollectionSizing.CreateHashSet<int>(objects.Count, objects.Count);
        TraverseReferences(objects, new PdfReference(catalogNumber, objects[catalogNumber].Generation), reachable, cancellationToken);
        int orphanCount = 0;
        int firstOrphan = int.MaxValue;
        foreach (PdfIndirectObject indirect in objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (reachable.Contains(indirect.ObjectNumber) || !IsSemanticObject(indirect)) continue;
            orphanCount++;
            firstOrphan = Math.Min(firstOrphan, indirect.ObjectNumber);
        }

        if (orphanCount == 0) return;
        diagnostics.Add(new PdfRepairDiagnostic("orphaned-semantic-objects", "Detected " + orphanCount + " unreachable semantic object(s), beginning with object " + firstOrphan + "; they remain available for forensic inspection and are not silently deleted during read.", firstOrphan, PdfRepairDisposition.DetectedOnly));
    }

    private static bool IsSemanticObject(PdfIndirectObject indirect) =>
        indirect.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary)
            ? IsSemanticType(summary.KnownType, summary.KnownSubtype)
            : IsSemanticObject(indirect.Value);

    private static bool IsSemanticObject(PdfObject value) {
        PdfDictionary? dictionary = value is PdfDictionary direct ? direct : value is PdfStream stream ? stream.Dictionary : null;
        return IsSemanticType(dictionary?.Get<PdfName>("Type")?.Name, dictionary?.Get<PdfName>("Subtype")?.Name);
    }

    private static bool IsSemanticType(string? type, string? subtype) =>
        type is "Page" or "Pages" or "Annot" or "Outlines" or "Filespec" || subtype is "Widget" or "Link" or "FileAttachment";

    private static void TraverseReferences(Dictionary<int, PdfIndirectObject> objects, PdfObject root, HashSet<int> reachable, System.Threading.CancellationToken cancellationToken) {
        var pending = new Stack<PdfObject>(); pending.Push(root);
        // References recorded by the load scan for objects that are not built yet, packed as number and generation.
        var pendingScanned = new Stack<long>();
        while (pending.Count > 0 || pendingScanned.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            if (pendingScanned.Count > 0) {
                long packed = pendingScanned.Pop();
                VisitReference((int)(packed >> 32), (int)packed);
                continue;
            }
            PdfObject value = pending.Pop();
            if (value is PdfReference reference) {
                VisitReference(reference.ObjectNumber, reference.Generation);
                continue;
            }
            // Indirect references are the only way a parsed PDF object graph can
            // contain cycles. Direct dictionaries and arrays are materialized as
            // bounded trees by the parser, so reference-identity hashing here only
            // repeats work for every container in otherwise valid documents.
            if (value is PdfArray array) {
                for (int i = 0; i < array.Items.Count; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    pending.Push(array.Items[i]);
                }
                continue;
            }
            PdfDictionary? dictionary = value is PdfDictionary direct ? direct : value is PdfStream stream ? stream.Dictionary : null;
            if (dictionary != null) {
                foreach (PdfObject item in dictionary.Items.Values) {
                    cancellationToken.ThrowIfCancellationRequested();
                    pending.Push(item);
                }
            }
        }

        void VisitReference(int objectNumber, int generation) {
            if (!reachable.Add(objectNumber)) return;
            if (!objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect) || indirect.Generation != generation) {
                reachable.Remove(objectNumber); // A bad generation must not hide a later valid reference.
            } else if (indirect.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary)) {
                foreach (long packed in summary.References) pendingScanned.Push(packed);
            } else {
                pending.Push(indirect.Value);
            }
        }
    }

    private static PdfRepairDiagnostic AddDefect(PdfLoadOptions options, List<PdfRepairDiagnostic> diagnostics, string code, string message, int? objectNumber, bool recovered) {
        if (options.ParsingMode == PdfParsingMode.Strict) throw PdfInvalidFile.Create(code, message, objectNumber);
        var diagnostic = new PdfRepairDiagnostic(code, message, objectNumber, recovered ? PdfRepairDisposition.Recovered : PdfRepairDisposition.DetectedOnly);
        diagnostics.Add(diagnostic);
        return diagnostic;
    }

    private static bool ResolvesTo(Dictionary<int, PdfIndirectObject> objects, PdfObject value, PdfDictionary expected) => ReferenceEquals(PdfObjectLookup.Resolve(objects, value), expected);

    // The /Parent check of RepairPageNode, answered from the load scan. A deferred leaf page has no /Kids, so
    // nothing else needs its dictionary.
    private static bool IsUnbuiltLeafPageOf(Dictionary<int, PdfIndirectObject> objects, PdfObject kidObject, PdfDictionary parent) {
        if (kidObject is not PdfReference reference ||
            !PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject kid) ||
            !kid.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary) ||
            !string.Equals(summary.KnownType, "Page", StringComparison.Ordinal) ||
            summary.ParentReference == PdfDeferredObjectSummary.NoReference) {
            return false;
        }

        return objects.TryGetValue((int)(summary.ParentReference >> 32), out PdfIndirectObject? parentObject) &&
            parentObject.Generation == (int)summary.ParentReference &&
            ReferenceEquals(parentObject.Value, parent);
    }

    private static PdfDictionary? ResolveDictionary(Dictionary<int, PdfIndirectObject> objects, PdfObject? value) => PdfObjectLookup.Resolve(objects, value) as PdfDictionary;
    private static PdfArray? ResolveArray(Dictionary<int, PdfIndirectObject> objects, PdfObject? value) => PdfObjectLookup.Resolve(objects, value) as PdfArray;
    private static int FindObjectNumber(Dictionary<int, PdfIndirectObject> objects, PdfObject value, System.Threading.CancellationToken cancellationToken) {
        foreach (PdfIndirectObject indirect in objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            // An object that has not been built cannot be the instance being looked up.
            if (!indirect.IsValueBuilt) continue;
            if (ReferenceEquals(indirect.Value, value) || indirect.Value is PdfStream stream && ReferenceEquals(stream.Dictionary, value)) return indirect.ObjectNumber;
        }
        return 0;
    }

}
