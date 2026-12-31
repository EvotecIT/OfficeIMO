namespace OfficeIMO.Pdf;

internal sealed partial class PdfReadDocument {
    private const int MaxReadTaggedContentDepth = 256;

    /// <summary>Tagged PDF structure metadata discovered from /MarkInfo and /StructTreeRoot.</summary>
    public PdfTaggedContentInfo? TaggedContent => ReadLogicalFeature(_taggedContentFeature);

    /// <summary>True when a readable tagged-PDF structure tree was discovered.</summary>
    public bool HasTaggedContent => TaggedContent is not null;

    private PdfTaggedContentInfo? ExtractTaggedContent(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDictionary? catalog = FindCatalog();
        if (catalog is null) {
            return null;
        }

        PdfDictionary? markInfo = ResolveDict(catalog.Items.TryGetValue("MarkInfo", out PdfObject? markInfoObject) ? markInfoObject : null);
        PdfObject? structTreeRootObject = catalog.Items.TryGetValue("StructTreeRoot", out PdfObject? rootObject) ? rootObject : null;
        PdfDictionary? structTreeRoot = ResolveDict(structTreeRootObject);
        if (structTreeRoot is null) {
            return null;
        }

        int? structTreeRootObjectNumber = structTreeRootObject is PdfReference rootReference ? rootReference.ObjectNumber : null;
        int? parentTreeObjectNumber = null;
        PdfDictionary? parentTree = null;
        if (structTreeRoot.Items.TryGetValue("ParentTree", out PdfObject? parentTreeObject)) {
            if (parentTreeObject is PdfReference parentTreeReference) {
                parentTreeObjectNumber = parentTreeReference.ObjectNumber;
            }

            parentTree = ResolveDict(parentTreeObject);
        }

        IReadOnlyList<int> rootElements = ReadStructureElementReferences(
            structTreeRoot.Items.TryGetValue("K", out PdfObject? kids) ? kids : null, cancellationToken);
        return new PdfTaggedContentInfo(
            markInfo is null ? null : TryReadBoolean(markInfo, "Marked"),
            markInfo is null ? null : TryReadBoolean(markInfo, "Suspects"),
            markInfo is null ? null : TryReadBoolean(markInfo, "UserProperties"),
            structTreeRootObjectNumber,
            parentTreeObjectNumber,
            TryReadInteger(structTreeRoot, "ParentTreeNextKey"),
            ReadRoleMap(structTreeRoot, cancellationToken),
            rootElements,
            parentTree is null ? Array.Empty<int>() : ReadParentTreeIndexes(parentTree, cancellationToken),
            ReadStructureElements(structTreeRoot, rootElements, cancellationToken));
    }

    private bool? TryReadBoolean(PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) &&
            ResolveObject(value) is PdfBoolean boolean
            ? boolean.Value
            : null;
    }

    private System.Collections.ObjectModel.ReadOnlyDictionary<string, string> ReadRoleMap(PdfDictionary structTreeRoot, System.Threading.CancellationToken cancellationToken) {
        PdfDictionary? roleMap = ResolveDict(structTreeRoot.Items.TryGetValue("RoleMap", out PdfObject? roleMapObject) ? roleMapObject : null);
        if (roleMap is null || roleMap.Items.Count == 0) {
            return EmptyReadOnlyDictionary();
        }

        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var entry in roleMap.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (TryFormatSimpleValue(entry.Value, out string? value, cancellationToken) && !string.IsNullOrEmpty(value)) {
                values[entry.Key] = value!;
            }
        }

        return values.Count == 0 ? EmptyReadOnlyDictionary() : new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(values);
    }

    private IReadOnlyList<PdfStructureElementInfo> ReadStructureElements(
        PdfDictionary structTreeRoot,
        IReadOnlyList<int> rootElements,
        System.Threading.CancellationToken cancellationToken) {
        var orderedElements = new List<(int ObjectNumber, PdfIndirectObject Indirect)>();
        bool inObjectOrder = true;
        int previousObjectNumber = int.MinValue;
        foreach (var item in _objects) {
            cancellationToken.ThrowIfCancellationRequested();
            if (HasStructElemType(item.Value)) {
                inObjectOrder &= previousObjectNumber < item.Key;
                previousObjectNumber = item.Key;
                orderedElements.Add((item.Key, item.Value));
            }
        }
        // Many producers leave out the optional type name. Such elements are known only by their place in the tree.
        var found = new HashSet<int>();
        for (int index = 0; index < orderedElements.Count; index++) found.Add(orderedElements[index].ObjectNumber);
        inObjectOrder &= !AddReferencedElements(rootElements, found, orderedElements);
        if (orderedElements.Count == 0) return Array.Empty<PdfStructureElementInfo>();

        PdfDictionary? classMap = ResolveDict(
            structTreeRoot.Items.TryGetValue("ClassMap", out PdfObject? classMapObject) ? classMapObject : null);
        var elements = new List<PdfStructureElementInfo>(orderedElements.Count);
        for (int index = 0; index < orderedElements.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            (int objectNumber, PdfIndirectObject indirect) = orderedElements[index];
            PdfStructureElementInfo element =
                indirect.ReadSimpleStructureElement(cancellationToken) is { } simple &&
                CreateSimpleStructureElement(objectNumber, simple, cancellationToken) is { } read
                    ? read
                    : ReadStructureElement(objectNumber, indirect, classMap, cancellationToken);
            elements.Add(element);
            inObjectOrder &= !AddReferencedElements(element.ChildElementObjectNumbers, found, orderedElements);
        }
        if (!inObjectOrder) {
            cancellationToken.ThrowIfCancellationRequested();
            elements.Sort(static (left, right) => left.ObjectNumber.CompareTo(right.ObjectNumber));
            cancellationToken.ThrowIfCancellationRequested();
        }

        return elements.AsReadOnly();
    }

    private bool AddReferencedElements(IReadOnlyList<int> references, HashSet<int> found, List<(int ObjectNumber, PdfIndirectObject Indirect)> elements) {
        bool added = false;
        for (int index = 0; index < references.Count; index++) {
            if (!found.Add(references[index])) continue;
            elements.Add((references[index], _objects[references[index]]));
            added = true;
        }
        return added;
    }

    private PdfStructureElementInfo ReadStructureElement(
        int objectNumber,
        PdfIndirectObject indirect,
        PdfDictionary? classMap,
        System.Threading.CancellationToken cancellationToken) {
        var dictionary = (PdfDictionary)indirect.ReadOnce();
        string? structureType = TryReadName(dictionary, "S");
        int rowSpan = 1;
        int columnSpan = 1;
        if (structureType is not null &&
            (dictionary.Items.ContainsKey("A") || dictionary.Items.ContainsKey("C"))) {
            ReadTableCellSpans(dictionary, classMap, ref rowSpan, ref columnSpan, cancellationToken);
        }

        int? pageObjectNumber = ReadReferenceObjectNumber(dictionary, "Pg");
        int objectReferenceCount = 0;
        IReadOnlyList<int> childElementObjectNumbers = Array.Empty<int>();
        IReadOnlyList<PdfMarkedContentReference> markedContentReferences = Array.Empty<PdfMarkedContentReference>();
        if (dictionary.Items.TryGetValue("K", out PdfObject? kids)) {
            if (kids is PdfNumber number) {
                if (TryGetNonNegativeInteger(number, out int markedContentId)) {
                    markedContentReferences = Array.AsReadOnly(
                        new[] { new PdfMarkedContentReference(pageObjectNumber, markedContentId) });
                }
            } else {
                var references = new List<PdfMarkedContentReference>();
                childElementObjectNumbers = ReadStructureChildren(
                    kids, pageObjectNumber, references, ref objectReferenceCount, cancellationToken);
                if (references.Count > 0) markedContentReferences = references.AsReadOnly();
            }
        }

        return new PdfStructureElementInfo(
            objectNumber,
            structureType,
            ReadReferenceObjectNumber(dictionary, "P"),
            pageObjectNumber,
            TryReadText(dictionary, "Lang"),
            TryReadText(dictionary, "Alt"),
            childElementObjectNumbers,
            markedContentReferences,
            objectReferenceCount,
            rowSpan,
            columnSpan);
    }

    private PdfStructureElementInfo? CreateSimpleStructureElement(
        int objectNumber,
        PdfSimpleStructureElement summary,
        System.Threading.CancellationToken cancellationToken) {
        long[] references = summary.References;
        int parentObjectNumber = (int)(references[0] >> 32);
        int? pageObjectNumber = summary.HasPageReference ? (int)(references[1] >> 32) : null;
        IReadOnlyList<int> children = Array.Empty<int>();
        IReadOnlyList<PdfMarkedContentReference> markedContent = Array.Empty<PdfMarkedContentReference>();
        if (summary.MarkedContentId is int markedContentId) {
            markedContent = Array.AsReadOnly(new[] { new PdfMarkedContentReference(pageObjectNumber, markedContentId) });
        } else if (summary.FirstChildReference < references.Length) {
            var childNumbers = new UniqueNumbers();
            for (int index = summary.FirstChildReference; index < references.Length; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                long reference = references[index];
                int childNumber = (int)(reference >> 32);
                int generation = unchecked((int)reference);
                // Other targets can be marked-content references or further containers. The full reader handles them.
                if (!IsStructElementReference(childNumber, generation)) return null;
                childNumbers.Add(childNumber);
            }
            children = childNumbers.ToReadOnly();
        }
        return new PdfStructureElementInfo(objectNumber, summary.Role, parentObjectNumber, pageObjectNumber,
            null, null, children, markedContent, 0, 1, 1);
    }

    /// <summary>
    /// Reads RowSpan and ColSpan from Table attribute objects. Classes from /C apply first;
    /// attributes on the element itself (/A) take precedence, as ISO 32000 requires.
    /// </summary>
    private void ReadTableCellSpans(
        PdfDictionary element,
        PdfDictionary? classMap,
        ref int rowSpan,
        ref int columnSpan,
        System.Threading.CancellationToken cancellationToken) {
        if (classMap is not null && element.Items.TryGetValue("C", out PdfObject? classesObject)) {
            PdfObject? classes = ResolveObject(classesObject);
            IReadOnlyList<PdfObject> names = classes is PdfArray classArray ? classArray.Items : classes is PdfName ? new[] { classes } : Array.Empty<PdfObject>();
            for (int index = 0; index < names.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (ResolveObject(names[index]) is PdfName name &&
                    classMap.Items.TryGetValue(name.Name, out PdfObject? classAttributes)) {
                    ApplyTableAttributeSpans(classAttributes, ref rowSpan, ref columnSpan, cancellationToken);
                }
            }
        }

        if (element.Items.TryGetValue("A", out PdfObject? attributes)) {
            ApplyTableAttributeSpans(attributes, ref rowSpan, ref columnSpan, cancellationToken);
        }
    }

    private void ApplyTableAttributeSpans(
        PdfObject? attributes,
        ref int rowSpan,
        ref int columnSpan,
        System.Threading.CancellationToken cancellationToken) {
        PdfObject? resolved = ResolveObject(attributes);
        if (resolved is PdfArray array) {
            // Revision numbers may follow attribute objects; only dictionaries carry values.
            for (int index = 0; index < array.Items.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (AsAttributeDictionary(ResolveObject(array.Items[index])) is PdfDictionary item) ApplyTableAttributeDictionary(item, ref rowSpan, ref columnSpan);
            }
            return;
        }
        if (AsAttributeDictionary(resolved) is PdfDictionary dictionary) ApplyTableAttributeDictionary(dictionary, ref rowSpan, ref columnSpan);
    }

    /// <summary>An attribute object is a dictionary or a stream whose dictionary holds the attributes.</summary>
    private static PdfDictionary? AsAttributeDictionary(PdfObject? value) =>
        value as PdfDictionary ?? (value as PdfStream)?.Dictionary;

    private void ApplyTableAttributeDictionary(PdfDictionary attributes, ref int rowSpan, ref int columnSpan) {
        if (!string.Equals(TryReadName(attributes, "O"), "Table", StringComparison.Ordinal)) return;
        if (attributes.Items.TryGetValue("RowSpan", out PdfObject? rowObject) &&
            ResolveObject(rowObject) is PdfNumber rowNumber &&
            TryGetNonNegativeInteger(rowNumber, out int rows) && rows > 0) {
            rowSpan = rows;
        }
        if (attributes.Items.TryGetValue("ColSpan", out PdfObject? columnObject) &&
            ResolveObject(columnObject) is PdfNumber columnNumber &&
            TryGetNonNegativeInteger(columnNumber, out int columns) && columns > 0) {
            columnSpan = columns;
        }
    }

    private IReadOnlyList<int> ReadStructureElementReferences(
        PdfObject? obj, System.Threading.CancellationToken cancellationToken) {
        var markedContentReferences = new List<PdfMarkedContentReference>();
        int objectReferenceCount = 0;
        return ReadStructureChildren(obj, null, markedContentReferences, ref objectReferenceCount, cancellationToken, onlyStructureReferences: true);
    }

    private IReadOnlyList<int> ReadStructureChildren(
        PdfObject? obj,
        int? inheritedPageObjectNumber,
        List<PdfMarkedContentReference> markedContentReferences,
        ref int objectReferenceCount,
        System.Threading.CancellationToken cancellationToken,
        bool onlyStructureReferences = false) {
        var childObjectNumbers = new UniqueNumbers();
        AddStructureChildData(obj, inheritedPageObjectNumber, childObjectNumbers, markedContentReferences, ref objectReferenceCount,
            onlyStructureReferences, new HashSet<PdfObject>(), 0, cancellationToken);
        return childObjectNumbers.ToReadOnly();
    }

    private void AddStructureChildData(
        PdfObject? obj,
        int? inheritedPageObjectNumber,
        UniqueNumbers childObjectNumbers,
        List<PdfMarkedContentReference> markedContentReferences,
        ref int objectReferenceCount,
        bool onlyStructureReferences,
        HashSet<PdfObject> ancestorContainers,
        int depth,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        RequireTaggedContentDepth(depth);
        if (obj is PdfReference reference && IsStructElementReference(reference.ObjectNumber, reference.Generation)) {
            childObjectNumbers.Add(reference.ObjectNumber);
            return;
        }

        PdfObject? resolved = ResolveObject(obj);
        if (resolved is PdfArray array) {
            // A repeated sibling may legitimately reuse an array; only ancestors form a cycle.
            if (!ancestorContainers.Add(array)) return;
            try {
                for (int i = 0; i < array.Items.Count; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    AddStructureChildData(array.Items[i], inheritedPageObjectNumber, childObjectNumbers, markedContentReferences,
                        ref objectReferenceCount, onlyStructureReferences, ancestorContainers, depth + 1, cancellationToken);
                }
            } finally {
                ancestorContainers.Remove(array);
            }

            return;
        }

        if (onlyStructureReferences) {
            return;
        }

        if (resolved is PdfNumber number && TryGetNonNegativeInteger(number, out int markedContentId)) {
            markedContentReferences.Add(new PdfMarkedContentReference(inheritedPageObjectNumber, markedContentId));
            return;
        }

        if (resolved is not PdfDictionary dictionary) {
            return;
        }

        string? type = TryReadName(dictionary, "Type");
        bool isMarkedContentReference = string.Equals(type, "MCR", StringComparison.Ordinal) ||
            (type is null && dictionary.Items.ContainsKey("MCID"));
        if (isMarkedContentReference) {
            int? pageObjectNumber = ReadReferenceObjectNumber(dictionary, "Pg") ?? inheritedPageObjectNumber;
            int? contentStreamObjectNumber = ReadReferenceObjectNumber(dictionary, "Stm");
            if (dictionary.Items.TryGetValue("MCID", out PdfObject? mcidObject) &&
                ResolveObject(mcidObject) is PdfNumber mcidNumber &&
                TryGetNonNegativeInteger(mcidNumber, out int referencedMcid)) {
                markedContentReferences.Add(new PdfMarkedContentReference(pageObjectNumber, referencedMcid, contentStreamObjectNumber));
            }
            return;
        }

        if (string.Equals(type, "OBJR", StringComparison.Ordinal)) {
            objectReferenceCount++;
            return;
        }

        if (dictionary.Items.TryGetValue("K", out PdfObject? nestedKids)) {
            if (!ancestorContainers.Add(dictionary)) return;
            try {
                int? nestedPageObjectNumber = ReadReferenceObjectNumber(dictionary, "Pg") ?? inheritedPageObjectNumber;
                AddStructureChildData(nestedKids, nestedPageObjectNumber, childObjectNumbers, markedContentReferences,
                    ref objectReferenceCount, onlyStructureReferences, ancestorContainers, depth + 1, cancellationToken);
            } finally {
                ancestorContainers.Remove(dictionary);
            }
        }
    }

    private bool IsStructElementReference(int objectNumber, int generation) =>
        _objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect) && indirect.Generation == generation &&
        (HasStructElemType(indirect) ||
            // A summary names every type the reader knows. Another one is built here to see that it has none.
            !(indirect.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary) && summary.KnownType is not null) &&
            indirect.ReadOnce() is PdfDictionary dictionary && PdfSyntax.IsStructureElement(dictionary));

    // The load scan recorded the type of an unbuilt value, unless a reference holds it, so nothing is built to find the elements.
    private bool HasStructElemType(PdfIndirectObject indirect) =>
        indirect.TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary) && (summary.KnownType is not null || !summary.MayCarrySignatureData)
            ? summary.KnownType == "StructElem"
            : indirect.ReadOnce() is PdfDictionary dictionary && TryReadName(dictionary, "Type") == "StructElem";

    private static int? ReadReferenceObjectNumber(PdfDictionary dictionary, string key) {
        return dictionary.Items.TryGetValue(key, out PdfObject? value) && value is PdfReference reference
            ? reference.ObjectNumber
            : null;
    }

    private IReadOnlyList<int> ReadParentTreeIndexes(PdfDictionary parentTree, System.Threading.CancellationToken cancellationToken) {
        var indexes = new UniqueNumbers();
        AddParentTreeIndexes(parentTree, indexes, new HashSet<int>(), 0, cancellationToken);
        return indexes.ToReadOnly();
    }

    private void AddParentTreeIndexes(PdfObject? treeObject, UniqueNumbers indexes, HashSet<int> visitedReferences, int depth, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        RequireTaggedContentDepth(depth);
        if (treeObject is PdfReference reference) {
            if (!visitedReferences.Add(reference.ObjectNumber)) {
                return;
            }

            treeObject = ResolveObject(reference);
        }

        if (treeObject is not PdfDictionary tree) {
            return;
        }

        if (tree.Items.TryGetValue("Nums", out PdfObject? numsObject) &&
            ResolveArray(numsObject) is PdfArray nums) {
            AddParentTreeNums(nums, indexes, cancellationToken);
        }

        if (!tree.Items.TryGetValue("Kids", out PdfObject? kidsObject) ||
            ResolveArray(kidsObject) is not PdfArray kids) {
            return;
        }

        for (int i = 0; i < kids.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            AddParentTreeIndexes(kids.Items[i], indexes, visitedReferences, depth + 1, cancellationToken);
        }
    }

    /// <summary>Bounds semantic tag traversal across indirect objects as well as directly nested syntax.</summary>
    private static void RequireTaggedContentDepth(int depth) {
        if (depth > MaxReadTaggedContentDepth) {
            throw new InvalidOperationException("Tagged PDF reading exceeded the structure nesting limit.");
        }
    }

    private void AddParentTreeNums(PdfArray nums, UniqueNumbers indexes, System.Threading.CancellationToken cancellationToken) {
        for (int i = 0; i + 1 < nums.Items.Count; i += 2) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(nums.Items[i]) is PdfNumber number &&
                TryGetNonNegativeInteger(number, out int index)) {
                indexes.Add(index);
            }
        }
    }

    // Distinct numbers in the order they were first added. Most elements have a few children, which are compared
    // directly; a document element or parent tree can hold one for every page or link, which needs the set.
    private sealed class UniqueNumbers {
        private const int MaximumCompared = 16;
        private readonly List<int> _values = new();
        private HashSet<int>? _seen;

        internal void Add(int value) {
            if (_values.Count < MaximumCompared) {
                if (_values.Contains(value)) return;
            } else {
                _seen ??= new HashSet<int>(_values);
                if (!_seen.Add(value)) return;
            }
            _values.Add(value);
        }

        internal IReadOnlyList<int> ToReadOnly() => _values.Count == 0 ? Array.Empty<int>() : _values.AsReadOnly();
    }

    private static System.Collections.ObjectModel.ReadOnlyDictionary<string, string> EmptyReadOnlyDictionary() {
        return new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(new Dictionary<string, string>(0, StringComparer.Ordinal));
    }
}
