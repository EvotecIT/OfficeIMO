namespace OfficeIMO.Pdf;

internal sealed partial class PdfReadDocument {
    private List<PdfReadPage> CollectPages(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        // Prefer true page tree traversal when possible (Catalog -> Pages -> Kids ...)
        var result = new List<PdfReadPage>();
        PdfDictionary? catalog = FindCatalog();
        if (catalog is not null) {
            var pagesNode = ResolveDict(catalog.Items.TryGetValue("Pages", out var v) ? v : null);
            if (pagesNode is not null) {
                var kids = ResolveArray(pagesNode.Items.TryGetValue("Kids", out var kidsObj) ? kidsObj : null);
                int kidCount = kids?.Items.Count ?? 0;
                // Kids is already materialized and therefore safe to use for the result
                // list. Keep the auxiliary set capped because invalid references need not
                // produce pages and must not force a second large eager allocation.
                result.Capacity = kidCount;
                var visitedNodes = new HashSet<PdfDictionary>();
                HashSet<int> visitedPages = PdfCollectionSizing.CreateHashSet<int>(
                    kidCount,
                    4_096);
                int pagesObjectNumber = v is PdfReference pagesReference ? pagesReference.ObjectNumber : 0;
                TraversePagesNodeDeepLimited(pagesNode, pagesObjectNumber, visitedNodes, visitedPages, result, limit: null, depth: 1, cancellationToken);
                KeepUnreadablePages(result, pagesNode, visitedPages, cancellationToken);
                if (result.Count == 0 && kidCount > 0) {
                    // Build a reachable candidate set from Kids only
                    var reachable = CollectReachableLeafCandidates(pagesNode, cancellationToken);
                    foreach (var id in reachable) {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (_objects.TryGetValue(id, out var ind) && ind.Value is PdfDictionary dict) {
                            AddPageWithinBudget(result, CreateReadPage(id, dict));
                        }
                    }
                }
            }
        }
        if (result.Count > 0) return result;

        // Fallback: scan all dictionaries; accept leaf candidates whose Parent chain leads to a /Pages node
        foreach (var kv in _objects) {
            cancellationToken.ThrowIfCancellationRequested();
            if (kv.Value.Value is PdfDictionary dict) {
                if (IsLeafPageByParent(dict)) AddPageWithinBudget(result, CreateReadPage(kv.Key, dict));
            }
        }
        try {
            result.Sort((a, b) => {
                cancellationToken.ThrowIfCancellationRequested();
                return a.ObjectNumber.CompareTo(b.ObjectNumber);
            });
        } catch (InvalidOperationException error) when (error.InnerException is OperationCanceledException) {
            cancellationToken.ThrowIfCancellationRequested();
            throw;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }

    private bool IsLikelyPage(PdfDictionary d) {
        // Heuristic when /Type is missing: leaf node has Contents, and page data can come from itself or inherited /Pages nodes.
        bool hasContents = d.Items.ContainsKey("Contents");
        bool hasRes = d.Items.ContainsKey("Resources") || HasInheritedValue(d, "Resources");
        bool hasMedia = HasMedia(d) || HasInheritedValue(d, "MediaBox") || HasInheritedValue(d, "CropBox");
        bool hasKids = ResolveArray(d.Items.TryGetValue("Kids", out var kidsObj) ? kidsObj : null) is not null;
        return !hasKids && hasContents && (hasRes || hasMedia);
    }

    private void TraversePagesNodeDeepLimited(PdfDictionary node, int nodeObjectNumber, HashSet<PdfDictionary> visitedNodes, HashSet<int> visitedPages, List<PdfReadPage> outList, int? limit, int depth, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > _options.Limits.MaxPageTreeDepth) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxPageTreeDepth), _options.Limits.MaxPageTreeDepth, depth);
        }

        if (!visitedNodes.Add(node)) {
            return;
        }
        if (visitedNodes.Count > _options.Limits.MaxPageTreeNodes) {
            throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxPageTreeNodes), _options.Limits.MaxPageTreeNodes, visitedNodes.Count);
        }

        var type = node.Get<PdfName>("Type")?.Name;
        if (type == "Page" || (type is null && IsLikelyPage(node))) {
            int objNum = nodeObjectNumber > 0 ? nodeObjectNumber : FindObjectNumberFor(node, cancellationToken);
            if (objNum > 0 && visitedPages.Add(objNum)) {
                if (type == "Page" || HasMedia(node) || HasInheritedValue(node, "MediaBox") || HasInheritedValue(node, "CropBox")) {
                    AddPageWithinBudget(outList, CreateReadPage(objNum, node));
                }
            }
            return;
        }
        var kids = ResolveArray(node.Items.TryGetValue("Kids", out var kidsObj) ? kidsObj : null);
        if (kids is null) return;
        for (int kidIndex = 0; kidIndex < kids.Items.Count; kidIndex++) {
            PdfObject kid = kids.Items[kidIndex];
            cancellationToken.ThrowIfCancellationRequested();
            if (limit.HasValue && outList.Count >= limit.Value) return;
            if (TryGetUnbuiltLeafPage(kid, out PdfIndirectObject? leafPage)) {
                // A leaf page whose load scan recorded /Type /Page is added without building its dictionary.
                if (visitedPages.Add(leafPage.ObjectNumber)) {
                    AddPageWithinBudget(outList, CreateReadPage(leafPage));
                    if (limit.HasValue && outList.Count >= limit.Value) return;
                }
                continue;
            }
            var d = ResolveDict(kid);
            if (d is null) {
                (_unreadableKids ??= new()).Add(new UnreadableKid(outList.Count, node, nodeObjectNumber, kids, kidIndex));
                continue;
            }
            var t = d.Get<PdfName>("Type")?.Name;
            int kidObjectNumber = kid is PdfReference kidReference ? kidReference.ObjectNumber : 0;
            if (t == "Pages" || (t is null && ResolveArray(d.Items.TryGetValue("Kids", out var dKidsObj) ? dKidsObj : null) is not null)) TraversePagesNodeDeepLimited(d, kidObjectNumber, visitedNodes, visitedPages, outList, limit, depth + 1, cancellationToken);
            else if ((t == "Page" || IsLikelyPage(d) || IsLeafPageByParent(d)) &&
                     (t == "Page" || HasMedia(d) || HasInheritedValue(d, "MediaBox") || HasInheritedValue(d, "CropBox"))) {
                int on = kidObjectNumber > 0 ? kidObjectNumber : FindObjectNumberFor(d, cancellationToken);
                if (on > 0 && visitedPages.Add(on)) {
                    AddPageWithinBudget(outList, CreateReadPage(on, d));
                    if (limit.HasValue && outList.Count >= limit.Value) return;
                }
            }
        }
    }

    private sealed class UnreadableKid(int pageIndex, PdfDictionary parent, int parentObjectNumber, PdfArray kids, int kidIndex) {
        internal int PageIndex { get; } = pageIndex;
        internal PdfDictionary Parent { get; } = parent;
        internal int ParentObjectNumber { get; } = parentObjectNumber;
        internal PdfArray Kids { get; } = kids;
        internal int KidIndex { get; } = kidIndex;
        internal PdfReference? Reference => Kids.Items[KidIndex] as PdfReference;
    }

    private List<UnreadableKid>? _unreadableKids;

    /// <summary>
    /// Puts an empty page where the page tree names a page that is damaged or missing, so the pages after it keep their
    /// numbers. The root's /Count tells whether such an entry was a page; without a readable one it is taken as a page.
    /// </summary>
    private void KeepUnreadablePages(List<PdfReadPage> pages, PdfDictionary pagesRoot, HashSet<int> visitedPages,
        System.Threading.CancellationToken cancellationToken) {
        List<UnreadableKid>? unreadable = _unreadableKids;
        _unreadableKids = null;
        // Strict parsing refuses such a page tree, and a file without any readable page has no numbering to keep.
        if (unreadable is null || pages.Count == 0 || _options.ParsingMode == PdfParsingMode.Strict) return;
        double missing = PdfSemanticRepairDiagnostics.ReadPageCount(_objects, pagesRoot) is double declared
            ? declared - pages.Count
            : unreadable.Count;
        // A new number must not take the one by which a link names another missing page.
        var reserved = new HashSet<int>(unreadable.Select(static entry => entry.Reference?.ObjectNumber ?? 0));
        int nextObjectNumber = _objects.Keys.Max();
        var merged = new List<PdfReadPage>(pages.Count + unreadable.Count);
        int copied = 0, inserted = 0;
        foreach (UnreadableKid entry in unreadable) {
            cancellationToken.ThrowIfCancellationRequested();
            if (inserted >= missing || pages.Count + inserted >= _options.Limits.MaxPages) break;
            var dictionary = new PdfDictionary();
            dictionary.Items["Type"] = new PdfName("Page");
            if (entry.ParentObjectNumber > 0 && _objects.TryGetValue(entry.ParentObjectNumber, out PdfIndirectObject? parent))
                dictionary.Items["Parent"] = new PdfReference(entry.ParentObjectNumber, parent.Generation);
            dictionary.Items["Resources"] = new PdfDictionary();
            while (copied < entry.PageIndex) merged.Add(pages[copied++]);
            if (!HasInheritedValue(entry.Parent, "MediaBox")) {
                PdfDictionary neighbor = (merged.Count > 0 ? merged[merged.Count - 1] : pages[0]).PageDictionary;
                dictionary.Items["MediaBox"] = neighbor.Items.TryGetValue("MediaBox", out PdfObject? mediaBox) ? mediaBox : DefaultMediaBox();
            }
            // Links and bookmarks name the missing page by its own number, so it is kept when nothing else uses it.
            PdfReference? reference = entry.Reference;
            if (reference is null || reference.ObjectNumber <= 0 || _objects.ContainsKey(reference.ObjectNumber)) {
                do {
                    if (nextObjectNumber == int.MaxValue) break;
                    nextObjectNumber++;
                } while (reserved.Contains(nextObjectNumber));
                if (_objects.ContainsKey(nextObjectNumber) || reserved.Contains(nextObjectNumber)) break;
                reference = new PdfReference(nextObjectNumber, 0);
                entry.Kids.Items[entry.KidIndex] = reference;
            }
            _objects.Add(reference.ObjectNumber, new PdfIndirectObject(reference.ObjectNumber, reference.Generation, dictionary));
            visitedPages.Add(reference.ObjectNumber);
            PdfReadPage page = CreateReadPage(reference.ObjectNumber, dictionary);
            page.IsMissingFromSource = true;
            merged.Add(page);
            inserted++;
        }
        while (copied < pages.Count) merged.Add(pages[copied++]);
        pages.Clear();
        pages.AddRange(merged);
    }

    private static PdfArray DefaultMediaBox() {
        var box = new PdfArray();
        foreach (double value in new[] { 0D, 0D, 612D, 792D }) box.Items.Add(new PdfNumber(value));
        return box;
    }

    private PdfReadPage CreateReadPage(int objectNumber, PdfDictionary pageDictionary) =>
        new PdfReadPage(
            objectNumber,
            pageDictionary,
            _objects,
            _options.Limits,
            _fontResourceCache,
            DemandTextExtractionAction,
            DemandContentExtractionAction,
            _options.IncludeArtifactText,
            _outputIntentColorTransform,
            _optionalContentVisibilityState,
            _options.PreferToUnicode, _options.UseWinAnsiFallback, _options.AdjustKerningFromTJ, _decodedStreamBudget);

    private PdfReadPage CreateReadPage(PdfIndirectObject pageObject) =>
        new PdfReadPage(
            pageObject.ObjectNumber,
            pageObject,
            _objects,
            _options.Limits,
            _fontResourceCache,
            DemandTextExtractionAction,
            DemandContentExtractionAction,
            _options.IncludeArtifactText,
            _outputIntentColorTransform,
            _optionalContentVisibilityState,
            _options.PreferToUnicode, _options.UseWinAnsiFallback, _options.AdjustKerningFromTJ, _decodedStreamBudget);

    // Every page shares the document's permission checks, so the delegates are created once.
    private Action DemandTextExtractionAction => _demandTextExtractionAction ??= DemandTextExtraction;

    private Action<string> DemandContentExtractionAction => _demandContentExtractionAction ??= DemandContentExtraction;

    private bool TryGetUnbuiltLeafPage(PdfObject kid, out PdfIndirectObject page) {
        page = null!;
        if (kid is not PdfReference reference ||
            !PdfObjectLookup.TryGet(_objects, reference, out PdfIndirectObject indirect) ||
            !indirect.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary) ||
            !string.Equals(summary.KnownType, "Page", StringComparison.Ordinal)) {
            return false;
        }

        page = indirect;
        return true;
    }

    private HashSet<int> CollectReachableLeafCandidates(PdfDictionary pagesRoot, System.Threading.CancellationToken cancellationToken) {
        var set = new HashSet<int>();
        var visited = new HashSet<PdfDictionary>();
        var stack = new Stack<(PdfDictionary Node, int Depth)>();
        stack.Push((pagesRoot, 1));
        while (stack.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            (PdfDictionary cur, int depth) = stack.Pop();
            if (depth > _options.Limits.MaxPageTreeDepth) {
                throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxPageTreeDepth), _options.Limits.MaxPageTreeDepth, depth);
            }

            if (!visited.Add(cur)) {
                continue;
            }

            if (visited.Count > _options.Limits.MaxPageTreeNodes) {
                throw PdfReadLimit.Exceeded(nameof(_options.Limits.MaxPageTreeNodes), _options.Limits.MaxPageTreeNodes, visited.Count);
            }

            var kids = ResolveArray(cur.Items.TryGetValue("Kids", out var kidsObj) ? kidsObj : null);
            if (kids is null) continue;
            foreach (var k in kids.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                var d = ResolveDict(k);
                if (d is null) continue;
                var t = d.Get<PdfName>("Type")?.Name;
                if (t == "Pages" || (t is null && ResolveArray(d.Items.TryGetValue("Kids", out var dKidsObj) ? dKidsObj : null) is not null)) stack.Push((d, depth + 1));
                else if (IsLikelyPage(d) || IsLeafPageByParent(d)) {
                    int on = k is PdfReference pageReference ? pageReference.ObjectNumber : FindObjectNumberFor(d, cancellationToken);
                    if (on > 0 && set.Add(on) && set.Count > _options.Limits.MaxPages) {
                        throw PdfReadLimit.TooManyPages(_options.Limits.MaxPages, set.Count);
                    }
                }
            }
        }
        return set;
    }

    private void AddPageWithinBudget(List<PdfReadPage> pages, PdfReadPage page) {
        if (pages.Count >= _options.Limits.MaxPages) {
            throw PdfReadLimit.TooManyPages(_options.Limits.MaxPages, pages.Count + 1L);
        }

        pages.Add(page);
    }
    private bool IsLeafPageByParent(PdfDictionary d) {
        if (!IsLikelyPage(d)) return false;
        // Follow Parent chain up until /Pages or no parent
        PdfDictionary? current = d;
        int guard = 0;
        while (current is not null && guard++ < 100) {
            if (!current.Items.TryGetValue("Parent", out var p)) break;
            var parent = ResolveDict(p);
            if (parent is null) break;
            var type = parent.Get<PdfName>("Type")?.Name;
            if (type == "Pages") return true;
            current = parent;
        }
        return false;
    }

    private bool HasInheritedValue(PdfDictionary start, string key) {
        PdfDictionary? current = start;
        int guard = 0;
        while (current is not null && guard++ < 100) {
            if (current.Items.ContainsKey(key)) {
                return true;
            }

            if (!current.Items.TryGetValue("Parent", out var parentObj)) {
                break;
            }

            var parent = ResolveDict(parentObj);
            if (parent is null) {
                break;
            }

            current = parent;
        }

        return false;
    }

    private static bool HasMedia(PdfDictionary d) => d.Items.ContainsKey("MediaBox") || d.Items.ContainsKey("CropBox");
}
