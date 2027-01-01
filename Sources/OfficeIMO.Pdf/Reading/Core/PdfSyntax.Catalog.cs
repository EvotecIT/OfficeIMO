namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    private static void ThrowIfEncryptedXrefStream(Dictionary<int, PdfIndirectObject> map,
        CancellationToken cancellationToken) {
        foreach (var entry in map.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (entry.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary)) {
                if (summary.HasEncryptKey && string.Equals(summary.KnownType, "XRef", StringComparison.Ordinal)) throw UnresolvedEncryption();
                continue;
            }
            PdfDictionary? dictionary = entry.Value switch {
                PdfDictionary directDictionary => directDictionary,
                PdfStream stream => stream.Dictionary,
                _ => null
            };

            if (dictionary is not null && dictionary.Get<PdfName>("Type")?.Name == "XRef" && dictionary.Items.ContainsKey("Encrypt")) {
                throw UnresolvedEncryption();
            }
        }
    }

    private static PdfUnsupportedEncryptionException UnresolvedEncryption() =>
        new("The PDF declares /Encrypt in a cross-reference stream, but its encryption dictionary could not be resolved.");

    // Whole-document type scans skip objects that are not built yet and whose load scan recorded a different /Type.
    private static bool IsUnbuiltWithOtherType(PdfIndirectObject entry, string type) =>
        entry.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary) && !string.Equals(summary.KnownType, type, StringComparison.Ordinal);

    internal static PdfDictionary? FindCatalog(Dictionary<int, PdfIndirectObject> map, string? trailerRaw = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (TryGetTrailerRootReference(trailerRaw, out PdfReference rootReference, cancellationToken) &&
            PdfObjectLookup.TryGet(map, rootReference, out var rootObject) &&
            rootObject.Value is PdfDictionary rootDictionary &&
            rootDictionary.Get<PdfName>("Type")?.Name == "Catalog") {
            return rootDictionary;
        }

        if (TryGetXrefStreamRootReference(map, out rootReference, cancellationToken) &&
            PdfObjectLookup.TryGet(map, rootReference, out rootObject) &&
            rootObject.Value is PdfDictionary xrefRootDictionary &&
            xrefRootDictionary.Get<PdfName>("Type")?.Name == "Catalog") {
            return xrefRootDictionary;
        }

        return FindCatalogByScan(map, cancellationToken);
    }

    private static PdfDictionary? FindCatalogByScan(Dictionary<int, PdfIndirectObject> map, CancellationToken cancellationToken) {
        foreach (var entry in map.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsUnbuiltWithOtherType(entry, "Catalog")) continue;
            if (entry.Value is PdfDictionary dictionary &&
                dictionary.Get<PdfName>("Type")?.Name == "Catalog") {
                return dictionary;
            }
        }

        return null;
    }

    internal static bool TryGetTrailerRootReference(string? trailerRaw, out PdfReference reference, CancellationToken cancellationToken) {
        return TryGetTrailerReference(trailerRaw, "Root", limits: null, out reference, cancellationToken);
    }

    private static bool TryGetXrefStreamRootReference(Dictionary<int, PdfIndirectObject> map, out PdfReference reference, CancellationToken cancellationToken) {
        reference = null!;
        int highestMatchingObjectNumber = int.MinValue;
        foreach (var entry in map.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (entry.ObjectNumber <= highestMatchingObjectNumber || IsUnbuiltWithOtherType(entry, "XRef")) {
                continue;
            }

            PdfDictionary? dictionary = entry.Value switch {
                PdfStream stream => stream.Dictionary,
                PdfDictionary directDictionary => directDictionary,
                _ => null
            };

            if (dictionary?.Get<PdfName>("Type")?.Name == "XRef" &&
                dictionary.Items.TryGetValue("Root", out var root) &&
                root is PdfReference rootReference &&
                ResolveObject(map, rootReference) is PdfDictionary rootDictionary &&
                rootDictionary.Get<PdfName>("Type")?.Name == "Catalog" &&
                rootReference.Generation >= 0) {
                reference = rootReference;
                highestMatchingObjectNumber = entry.ObjectNumber;
            }
        }

        return highestMatchingObjectNumber != int.MinValue;
    }

    private static PdfObject? ResolveObject(Dictionary<int, PdfIndirectObject> map, PdfObject? value) {
        return PdfObjectLookup.Resolve(map, value);
    }

    private static bool IsDestinationForKnownPage(Dictionary<int, PdfIndirectObject> map, PdfArray destination) {
        return destination.Items.Count > 0 &&
            destination.Items[0] is PdfReference pageReference &&
            PdfObjectLookup.TryGet(map, pageReference, out var pageObject) &&
            pageObject.Value is PdfDictionary pageDictionary &&
            pageDictionary.Get<PdfName>("Type")?.Name == "Page";
    }

    private static bool IsDestinationForKnownPage(Dictionary<int, PdfIndirectObject> map, PdfObject destination, CancellationToken cancellationToken = default) {
        var visitedReferences = new HashSet<(int ObjectNumber, int Generation)>();
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            if (destination is PdfReference reference) {
                if (!visitedReferences.Add((reference.ObjectNumber, reference.Generation)) ||
                    !PdfObjectLookup.TryGet(map, reference, out var indirect)) {
                    return false;
                }

                destination = indirect.Value;
                continue;
            }

            if (destination is PdfDictionary dictionary &&
                dictionary.Items.TryGetValue("D", out var explicitDestination)) {
                destination = explicitDestination;
                continue;
            }

            return destination is PdfArray array && IsDestinationForKnownPage(map, array);
        }
    }

    private static bool IsSupportedGoToActionDictionary(Dictionary<int, PdfIndirectObject> map, PdfDictionary dictionary, CancellationToken cancellationToken = default) {
        // The optional /Type /Action entry does not change the action.
        int expectedEntries = dictionary.Get<PdfName>("Type")?.Name == "Action" ? 3 : 2;
        return dictionary.Items.Count == expectedEntries &&
            dictionary.Get<PdfName>("S")?.Name == "GoTo" &&
            dictionary.Items.TryGetValue("D", out var destination) &&
            IsDestinationForKnownPage(map, destination, cancellationToken);
    }

    private static bool IsSupportedOutlineAction(Dictionary<int, PdfIndirectObject> map, PdfObject action, CancellationToken cancellationToken) {
        if (ResolveObject(map, action) is not PdfDictionary dictionary || dictionary.Get<PdfName>("S")?.Name != "GoTo" ||
            !dictionary.Items.TryGetValue("D", out PdfObject? destination)) {
            return false;
        }

        foreach (string key in dictionary.Items.Keys) {
            // Some producers add /NewWindow, which has no meaning for a destination in the same file.
            if (key is not ("S" or "D" or "NewWindow") && !(key == "Type" && dictionary.Get<PdfName>("Type")?.Name == "Action")) {
                return false;
            }
        }

        // The catalog keeps the destination that a string or a name refers to.
        return ResolveObject(map, destination) is PdfStringObj or PdfName ||
            IsDestinationForKnownPage(map, destination, cancellationToken);
    }

    private static bool IsSimpleCatalogDictionary(PdfDictionary dictionary, CancellationToken cancellationToken = default) {
        foreach (var value in dictionary.Items.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsSimpleCatalogValue(value, cancellationToken)) {
                return false;
            }
        }

        return true;
    }

    private static bool IsSimpleCatalogValue(PdfObject value, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        switch (value) {
            case PdfNumber:
            case PdfBoolean:
            case PdfName:
            case PdfStringObj:
            case PdfNull:
                return true;
            case PdfArray array:
                foreach (var item in array.Items) {
                    if (!IsSimpleCatalogValue(item, cancellationToken)) {
                        return false;
                    }
                }

                return true;
            default:
                return false;
        }
    }

    private static bool IsSupportedCatalogXmpMetadataStream(Dictionary<int, PdfIndirectObject> map, PdfObject value, CancellationToken cancellationToken = default) {
        if (value is not PdfReference reference ||
            !PdfObjectLookup.TryGet(map, reference, out var indirect) ||
            indirect.Value is not PdfStream stream ||
            stream.Dictionary.Get<PdfName>("Type")?.Name != "Metadata" ||
            stream.Dictionary.Get<PdfName>("Subtype")?.Name != "XML") {
            return false;
        }

        foreach (var entry in stream.Dictionary.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.Equals(entry.Key, "Length", StringComparison.Ordinal)) {
                continue;
            }

            if (!IsSimpleCatalogValue(entry.Value, cancellationToken)) {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// True when catalog data reaches only plain values and never a page or an object the file doesn't define.
    /// Damaged or generated files link such objects in chains longer than the call stack, so the walk uses its own stack.
    /// </summary>
    internal static bool IsSupportedCatalogMetadataGraph(
        Dictionary<int, PdfIndirectObject> map,
        PdfObject value,
        HashSet<int> visitedReferences,
        CancellationToken cancellationToken) {
        var pending = new Stack<PdfObject>();
        pending.Push(value);
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfObject current = pending.Pop();
            switch (current) {
                case PdfNumber:
                case PdfBoolean:
                case PdfName:
                case PdfStringObj:
                case PdfNull:
                    break;
                case PdfReference reference:
                    // Look up first: a second reference with a wrong generation has to fail even when the object was seen.
                    if (!PdfObjectLookup.TryGet(map, reference, out var indirect)) return false;
                    if (visitedReferences.Add(reference.ObjectNumber)) pending.Push(indirect.Value);
                    break;
                case PdfArray array:
                    foreach (PdfObject item in array.Items) pending.Push(item);
                    break;
                case PdfDictionary or PdfStream:
                    PdfDictionary dictionary = current as PdfDictionary ?? ((PdfStream)current).Dictionary;
                    if (IsPageDictionary(dictionary)) return false;
                    foreach (PdfObject item in dictionary.Items.Values) pending.Push(item);
                    break;
                default:
                    return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Proves that an outline graph can be copied and retargeted by the page rewriters: it reaches only pages,
    /// plain values and GoTo actions to known pages or named destinations. When the document is tagged, an outline item's /SE
    /// structure-element reference is owned by the tagged-content rewrite, so it is not walked as outline data.
    /// </summary>
    internal static bool IsSupportedOutlineGraph(
        Dictionary<int, PdfIndirectObject> map,
        PdfObject value,
        HashSet<int> visitedReferences,
        bool structureTreeOwnsElements,
        CancellationToken cancellationToken) {
        // Outline items chain through /First, /Next and /Parent, so real documents and malformed ones
        // nest far deeper than the call stack allows; walk the graph with an explicit stack instead.
        var pending = new Stack<PdfObject>();
        pending.Push(value);
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            switch (pending.Pop()) {
                case PdfNumber:
                case PdfBoolean:
                case PdfName:
                case PdfStringObj:
                case PdfNull:
                    break;
                case PdfReference reference:
                    if (!visitedReferences.Add(reference.ObjectNumber)) {
                        break;
                    }

                    if (!PdfObjectLookup.TryGet(map, reference, out var indirect)) {
                        return false;
                    }

                    if (!IsPageDictionary(indirect.Value)) {
                        pending.Push(indirect.Value);
                    }

                    break;
                case PdfArray array:
                    for (int index = array.Items.Count - 1; index >= 0; index--) {
                        pending.Push(array.Items[index]);
                    }

                    break;
                case PdfDictionary dictionary:
                    if (IsPageDictionary(dictionary)) {
                        break;
                    }

                    if (dictionary.Items.ContainsKey("AA")) {
                        return false;
                    }

                    if (dictionary.Items.TryGetValue("A", out var action) &&
                        !IsSupportedOutlineAction(map, action, cancellationToken)) {
                        return false;
                    }

                    foreach (var item in dictionary.Items) {
                        if (structureTreeOwnsElements && item.Key == "SE" && dictionary.Items.ContainsKey("Title") &&
                            IsStructureElementReference(map, item.Value)) {
                            continue;
                        }

                        pending.Push(item.Value);
                    }

                    break;
                default:
                    return false;
            }
        }

        return true;
    }

    internal static bool IsStructureElementReference(Dictionary<int, PdfIndirectObject> map, PdfObject value) =>
        value is PdfReference reference &&
        PdfObjectLookup.TryGet(map, reference, out var indirect) &&
        indirect.Value is PdfDictionary element && IsStructureElement(element);

    /// <summary>Whether the dictionary is a structure element. The type name is optional, while the structure type and the parent reference are required.</summary>
    internal static bool IsStructureElement(PdfDictionary dictionary) =>
        dictionary.Get<PdfName>("Type") is { } type
            ? type.Name == "StructElem"
            : dictionary.Get<PdfName>("S") is not null && dictionary.Items.TryGetValue("P", out PdfObject? parent) && parent is PdfReference;

    private static bool IsPageDictionary(PdfObject value) {
        return value is PdfDictionary dictionary &&
            dictionary.Get<PdfName>("Type")?.Name == "Page";
    }

    private static bool TryGetEmbeddedFilesNameTree(
        Dictionary<int, PdfIndirectObject> map,
        PdfObject names,
        out PdfObject embeddedFiles) {
        embeddedFiles = PdfNull.Instance;
        PdfDictionary? namesDictionary = ResolveObject(map, names) as PdfDictionary;
        if (namesDictionary is null ||
            !namesDictionary.Items.TryGetValue("EmbeddedFiles", out var embeddedFileTree)) {
            return false;
        }

        embeddedFiles = embeddedFileTree;
        return true;
    }

    private static bool TryGetNamedDestinationNameTree(
        Dictionary<int, PdfIndirectObject> map,
        PdfObject names,
        out PdfObject namedDestinations) {
        namedDestinations = PdfNull.Instance;
        PdfDictionary? namesDictionary = ResolveObject(map, names) as PdfDictionary;
        if (namesDictionary is null ||
            !namesDictionary.Items.TryGetValue("Dests", out var namedDestinationTree)) {
            return false;
        }

        namedDestinations = namedDestinationTree;
        return true;
    }

    private static bool IsSupportedPageLabelTree(Dictionary<int, PdfIndirectObject> map, PdfObject pageLabels, CancellationToken cancellationToken) {
        PdfDictionary? tree = ResolveObject(map, pageLabels) as PdfDictionary;
        if (tree is null ||
            tree.Items.ContainsKey("Kids") ||
            !tree.Items.TryGetValue("Nums", out var numsObject) ||
            ResolveObject(map, numsObject) is not PdfArray nums ||
            nums.Items.Count % 2 != 0) {
            return false;
        }

        for (int i = 0; i < nums.Items.Count; i += 2) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(map, nums.Items[i]) is not PdfNumber pageIndex ||
                pageIndex.Value < 0 ||
                pageIndex.Value > int.MaxValue ||
                Math.Truncate(pageIndex.Value) != pageIndex.Value ||
                ResolveObject(map, nums.Items[i + 1]) is not PdfDictionary labelDictionary) {
                return false;
            }

            foreach (var value in labelDictionary.Items.Values) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!IsSimpleCatalogValue(value, cancellationToken)) {
                    return false;
                }
            }
        }

        return true;
    }

    private static bool IsSupportedNamedDestinationNameTree(
        Dictionary<int, PdfIndirectObject> map,
        PdfObject namedDestinations,
        PdfReadLimits limits,
        CancellationToken cancellationToken) {
        int traversedNodes = 0;
        return TryCollectNamedDestinationNameTreeEntries(map, namedDestinations, new HashSet<int>(), 0, limits, ref traversedNodes, cancellationToken);
    }

    private static bool TryCollectNamedDestinationNameTreeEntries(
        Dictionary<int, PdfIndirectObject> map,
        PdfObject value,
        HashSet<int> visitedReferences,
        int depth,
        PdfReadLimits limits,
        ref int traversedNodes,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > limits.MaxNameTreeDepth) {
            return false;
        }

        if (value is PdfReference reference) {
            if (!visitedReferences.Add(reference.ObjectNumber) ||
                !PdfObjectLookup.TryGet(map, reference, out var indirect)) {
                return false;
            }

            if (++traversedNodes > limits.MaxNameTreeNodes) {
                return false;
            }

            value = indirect.Value;
        }

        if (value is not PdfDictionary tree) {
            return false;
        }

        bool hasNames = tree.Items.TryGetValue("Names", out var namesObject);
        bool hasKids = tree.Items.TryGetValue("Kids", out var kidsObject);
        if (hasNames && hasKids) {
            return false;
        }

        if (hasNames) {
            if (ResolveObject(map, namesObject) is not PdfArray names ||
                names.Items.Count % 2 != 0) {
                return false;
            }

            for (int i = 0; i < names.Items.Count; i += 2) {
                cancellationToken.ThrowIfCancellationRequested();
                if (names.Items[i] is not PdfStringObj) {
                    return false;
                }

                PdfObject? destination = ResolveObject(map, names.Items[i + 1]);
                if (destination is null || !IsDestinationForKnownPage(map, destination, cancellationToken)) {
                    return false;
                }
            }
        }

        if (hasKids) {
            if (ResolveObject(map, kidsObject) is not PdfArray kids) {
                return false;
            }

            foreach (var kid in kids.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                if (kid is not PdfReference) {
                    return false;
                }

                if (!TryCollectNamedDestinationNameTreeEntries(map, kid, visitedReferences, depth + 1, limits, ref traversedNodes, cancellationToken)) {
                    return false;
                }
            }
        }

        return hasNames || hasKids;
    }

    internal static bool ContainsAnyPdfName(string text, params string[] names) =>
        ContainsAnyPdfName(new PdfStringContentText(text), names, CancellationToken.None);

    internal static bool ContainsAnyPdfName(
        string text,
        CancellationToken cancellationToken,
        params string[] names) =>
        ContainsAnyPdfName(new PdfStringContentText(text), names, cancellationToken);

    /// <summary>Raw name probe over the file bytes, read as Latin-1 text in place.</summary>
    internal static bool ContainsAnyPdfName(
        ReadOnlyMemory<byte> pdf,
        CancellationToken cancellationToken,
        params string[] names) =>
        ContainsAnyPdfName(new PdfByteContentText(pdf), names, cancellationToken);

    private static bool ContainsAnyPdfName<TText>(
        TText text,
        string[] names,
        CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        cancellationToken.ThrowIfCancellationRequested();
        for (int i = 0; i < names.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ContainsPdfName(text, names[i], cancellationToken)) return true;
        }
        return false;
    }

    private static bool ContainsPdfName<TText>(
        TText text,
        string name,
        CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        string token = "/" + name;
        const int window = 65536;
        int index = 0;
        while (index <= text.Length - token.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            // Each window overlaps the next by one token, so a match is found in the window where it starts.
            int count = Math.Min(text.Length - index, window + token.Length - 1);
            int found = text.IndexOf(token, index, count);
            if (found < 0) {
                index += window;
                continue;
            }

            int after = found + token.Length;
            if (after >= text.Length || IsPdfDelimiter(text[after]) || char.IsWhiteSpace(text[after])) return true;
            index = after;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return false;
    }

    private static bool ContainsParsedOrFallbackPdfName(byte[] pdf, params string[] names) =>
        ContainsParsedOrFallbackPdfName(pdf, null, names);

    private static bool ContainsParsedOrFallbackPdfName(byte[] pdf, PdfLoadOptions? options, params string[] names) {
        try {
            var (objects, trailer) = ParseObjects(pdf, options, out PdfRepairReport repairReport);
            if (FindCatalog(objects, trailer) is null)
                return ContainsAnyPdfName(pdf, CancellationToken.None, names);
            return ContainsAnyDocumentPdfName(pdf, objects, repairReport, names);
        } catch (Exception ex) when (ShouldSuppressParsedPdfNameException(ex, options)) {
            // Malformed or unauthenticated input retains the conservative raw probe.
            return ContainsAnyPdfName(pdf, CancellationToken.None, names);
        }
    }

    internal static bool ContainsAnyDocumentPdfName(ReadOnlyMemory<byte> pdf, IReadOnlyDictionary<int, PdfIndirectObject> objects,
        PdfRepairReport repairReport, params string[] names) =>
        ContainsAnyParsedPdfName(objects, names) ||
        (repairReport.HasIncompleteObjectCoverage && ContainsAnyPdfName(pdf, CancellationToken.None, names));

    internal static bool ContainsAnyDocumentPdfName(ReadOnlyMemory<byte> pdf, IReadOnlyDictionary<int, PdfIndirectObject> objects,
        PdfRepairReport repairReport, CancellationToken cancellationToken, params string[] names) =>
        ContainsAnyDocumentPdfName(new PdfByteContentText(pdf), objects, repairReport, cancellationToken, names);

    private static bool ContainsAnyDocumentPdfName(PdfByteContentText pdf, IReadOnlyDictionary<int, PdfIndirectObject> objects,
        PdfRepairReport repairReport, CancellationToken cancellationToken, params string[] names) {
        var requested = new HashSet<string>(StringComparer.Ordinal);
        foreach (string name in names) {
            cancellationToken.ThrowIfCancellationRequested();
            requested.Add(name);
        }
        if (CollectParsedPdfNames(objects, requested, cancellationToken).Count > 0) return true;
        return repairReport.HasIncompleteObjectCoverage &&
            ContainsAnyPdfName(pdf, names, cancellationToken);
    }

    internal static bool ContainsAnyParsedPdfName(
        IReadOnlyDictionary<int, PdfIndirectObject> objects,
        params string[] names) {
        var nameSet = new HashSet<string>(names, StringComparer.Ordinal);
        Func<string, bool> contains = nameSet.Contains;
        foreach (PdfIndirectObject indirectObject in objects.Values) {
            if (VisitParsedPdfNames(indirectObject.Value, contains)) {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Collects only requested names from the parsed object graph in one pass. String values and
    /// stream payloads are intentionally excluded; callers handle incomplete coverage separately.
    /// </summary>
    internal static HashSet<string> CollectParsedPdfNames(
        IReadOnlyDictionary<int, PdfIndirectObject> objects,
        HashSet<string> requestedNames,
        CancellationToken cancellationToken) {
        var found = new HashSet<string>(StringComparer.Ordinal);
        bool Collect(string name) {
            if (requestedNames.Contains(name)) found.Add(name);
            return false;
        }
        Func<string, bool> collect = Collect;
        // Objects that are not built yet carry the marker names their load scan saw, so they stay unparsed.
        bool useSummaries = PdfDeferredMarkerNames.TracksAll(requestedNames);
        ulong summaryNames = 0;

        foreach (PdfIndirectObject indirectObject in objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (useSummaries && indirectObject.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary)) {
                summaryNames |= summary.MarkerNames;
                continue;
            }
            VisitParsedPdfNames(indirectObject.Value, collect, cancellationToken);
        }

        for (int bit = 0; summaryNames != 0; bit++, summaryNames >>= 1) {
            if ((summaryNames & 1UL) != 0) Collect(PdfDeferredMarkerNames.GetName(bit));
        }

        return found;
    }

    /// <summary>Matches requested name groups reachable from one parsed root in a single bounded graph walk.</summary>
    internal static int MatchReachableParsedPdfNameGroups(
        PdfObject root,
        Dictionary<int, PdfIndirectObject> objects,
        IReadOnlyList<HashSet<string>> requestedNameGroups,
        CancellationToken cancellationToken) {
        if (requestedNameGroups.Count == 0 || requestedNameGroups.Count > 30) {
            throw new ArgumentOutOfRangeException(
                nameof(requestedNameGroups),
                requestedNameGroups.Count,
                "Reachable PDF name matching requires between 1 and 30 groups.");
        }

        int matchedGroups = 0;
        int allGroups = (1 << requestedNameGroups.Count) - 1;
        var visitedObjectNumbers = new HashSet<int>();
        var visitedContainers = new HashSet<PdfObject>();
        var pending = new Stack<PdfObject>();
        // Objects that are not built yet are matched from the marker names and references their load scan recorded.
        bool useSummaries = true;
        for (int groupIndex = 0; groupIndex < requestedNameGroups.Count && useSummaries; groupIndex++) {
            useSummaries = PdfDeferredMarkerNames.TracksAll(requestedNameGroups[groupIndex]);
        }
        var pendingReferences = new Stack<long>();
        pending.Push(root);
        while (pending.Count > 0 || pendingReferences.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            if (pendingReferences.Count > 0) {
                long packed = pendingReferences.Pop();
                if (VisitReference((int)(packed >> 32), (int)packed)) return matchedGroups;
                continue;
            }
            PdfObject value = pending.Pop();

            if (value is PdfReference reference) {
                if (VisitReference(reference.ObjectNumber, reference.Generation)) return matchedGroups;
                continue;
            }
            if (value is PdfName name) {
                if (MatchName(name.Name)) return matchedGroups;
                continue;
            }
            if (value is PdfStream stream) {
                if (visitedContainers.Add(stream)) pending.Push(stream.Dictionary);
                continue;
            }
            if (value is PdfArray array) {
                if (!visitedContainers.Add(array)) continue;
                for (int index = array.Items.Count - 1; index >= 0; index--) {
                    cancellationToken.ThrowIfCancellationRequested();
                    pending.Push(array.Items[index]);
                }
                continue;
            }
            if (value is not PdfDictionary dictionary || !visitedContainers.Add(dictionary)) continue;
            foreach (KeyValuePair<string, PdfObject> item in dictionary.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                if (MatchName(item.Key)) return matchedGroups;
                pending.Push(item.Value);
            }
        }

        return matchedGroups;

        // Returns true once every group has matched.
        bool VisitReference(int objectNumber, int generation) {
            if (!objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect) ||
                indirect.Generation != generation ||
                !visitedObjectNumbers.Add(objectNumber)) {
                return false;
            }
            if (useSummaries && indirect.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary)) {
                for (ulong names = summary.MarkerNames, bit = 0; names != 0; bit++, names >>= 1) {
                    if ((names & 1UL) != 0 && MatchName(PdfDeferredMarkerNames.GetName((int)bit))) return true;
                }
                long[] references = summary.References;
                for (int index = references.Length - 1; index >= 0; index--) pendingReferences.Push(references[index]);
                return false;
            }
            pending.Push(indirect.Value);
            return false;
        }

        bool MatchName(string name) {
            for (int groupIndex = 0; groupIndex < requestedNameGroups.Count; groupIndex++) {
                int groupBit = 1 << groupIndex;
                if ((matchedGroups & groupBit) == 0 && requestedNameGroups[groupIndex].Contains(name)) {
                    matchedGroups |= groupBit;
                }
            }
            return matchedGroups == allGroups;
        }
    }

    private static bool ShouldSuppressParsedPdfNameException(Exception exception, PdfLoadOptions? options) {
        if (exception is OperationCanceledException || exception is OutOfMemoryException || exception is StackOverflowException) {
            return false;
        }

        return options is null || exception is not (PdfEncryptionException or OfficePasswordException);
    }

    private static bool VisitParsedPdfNames(PdfObject value, Func<string, bool> visit, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        switch (value) {
            case PdfName name:
                return visit(name.Name);
            case PdfDictionary dictionary:
                foreach (var item in dictionary.Items) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (visit(item.Key) || VisitParsedPdfNames(item.Value, visit, cancellationToken)) {
                        return true;
                    }
                }

                return false;
            case PdfArray array:
                foreach (PdfObject item in array.Items) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (VisitParsedPdfNames(item, visit, cancellationToken)) {
                        return true;
                    }
                }

                return false;
            case PdfStream stream:
                return VisitParsedPdfNames(stream.Dictionary, visit, cancellationToken);
            default:
                return false;
        }
    }

}
