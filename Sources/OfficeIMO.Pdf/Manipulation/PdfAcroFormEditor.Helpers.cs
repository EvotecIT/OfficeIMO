namespace OfficeIMO.Pdf;

internal static partial class PdfAcroFormEditor {
    private sealed class EditableField {
        internal EditableField(string fullName, string? fieldType, PdfDictionary dictionary, PdfArray owner, PdfObject reference, IReadOnlyList<int> widgetObjectNumbers, IReadOnlyList<int> objectNumbers) {
            FullName = fullName; FieldType = fieldType; Dictionary = dictionary; Owner = owner; Reference = reference; WidgetObjectNumbers = widgetObjectNumbers; ObjectNumbers = objectNumbers;
        }
        internal string FullName { get; }
        internal string? FieldType { get; }
        internal PdfDictionary Dictionary { get; }
        internal PdfArray Owner { get; }
        internal PdfObject Reference { get; }
        internal IReadOnlyList<int> WidgetObjectNumbers { get; }
        internal IReadOnlyList<int> ObjectNumbers { get; }
    }

    private static PdfDictionary RequireCatalog(Dictionary<int, PdfIndirectObject> objects, PdfDocumentSecurityInfo security) {
        if (!security.RootObjectNumber.HasValue || !objects.TryGetValue(security.RootObjectNumber.Value, out PdfIndirectObject? root) || root.Value is not PdfDictionary catalog) throw new InvalidOperationException("PDF catalog is not readable.");
        return catalog;
    }

    private static PdfDictionary EnsureAcroForm(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog, out PdfArray fields) {
        PdfDictionary? acroForm = catalog.Items.TryGetValue("AcroForm", out PdfObject? value) ? ResolveDictionary(objects, value) : null;
        if (acroForm is null) {
            int objectNumber = objects.Count == 0 ? 1 : objects.Keys.Max() + 1;
            acroForm = new PdfDictionary(); objects[objectNumber] = new PdfIndirectObject(objectNumber, 0, acroForm); catalog.Items["AcroForm"] = new PdfReference(objectNumber, 0);
        }
        bool hasFields = acroForm.Items.TryGetValue("Fields", out PdfObject? fieldsObject);
        fields = hasFields ? ResolveArray(objects, fieldsObject) ?? new PdfArray() : new PdfArray();
        if (!hasFields || ResolveArray(objects, fieldsObject) is null) acroForm.Items["Fields"] = fields;
        return acroForm;
    }

    private static EditableField RequireField(Dictionary<int, PdfIndirectObject> objects, PdfArray fields, string name, System.Threading.CancellationToken cancellationToken) => FindField(objects, fields, name, includeNonterminalFields: false, cancellationToken) ?? throw new ArgumentException("PDF form field was not found: " + name, nameof(name));

    private static EditableField RequireFieldSubtree(Dictionary<int, PdfIndirectObject> objects, PdfArray fields, string name, System.Threading.CancellationToken cancellationToken) => FindField(objects, fields, name, includeNonterminalFields: true, cancellationToken) ?? throw new ArgumentException("PDF form field was not found: " + name, nameof(name));

    private static EditableField? FindField(Dictionary<int, PdfIndirectObject> objects, PdfArray fields, string name, bool includeNonterminalFields, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var found = new List<EditableField>();
        CollectFields(objects, fields, null, null, found, new HashSet<int>(), includeNonterminalFields, cancellationToken);
        EditableField? match = null;
        for (int i = 0; i < found.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!string.Equals(found[i].FullName, name, StringComparison.Ordinal)) continue;
            if (match is not null) throw new InvalidOperationException("PDF contains duplicate fully qualified form field names: " + name);
            match = found[i];
        }
        return match;
    }

    private static bool FieldPathExists(Dictionary<int, PdfIndirectObject> objects, PdfArray fields, string name, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var pending = new Stack<(PdfArray Owner, string? ParentName)>();
        var visited = new HashSet<int>();
        pending.Push((fields, null));
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            (PdfArray owner, string? parentName) = pending.Pop();
            for (int index = 0; index < owner.Items.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (owner.Items[index] is not PdfReference reference || !visited.Add(reference.ObjectNumber)) {
                    throw new NotSupportedException("Transactional AcroForm editing requires an acyclic indirect field tree.");
                }
                PdfDictionary field = RequireDictionary(objects, reference.ObjectNumber);
                string? fullName = CombineName(parentName, ReadText(field, "T"));
                if (string.Equals(fullName, name, StringComparison.Ordinal)) return true;
                if (!field.Items.TryGetValue("Kids", out PdfObject? kidsObject) || ResolveArray(objects, kidsObject) is not PdfArray kids) continue;
                bool hasNamedFieldKids = false;
                for (int kidIndex = 0; kidIndex < kids.Items.Count; kidIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    PdfDictionary? kid = ResolveDictionary(objects, kids.Items[kidIndex]);
                    if (kid is not null && !string.IsNullOrEmpty(ReadText(kid, "T"))) {
                        hasNamedFieldKids = true;
                        break;
                    }
                }
                if (hasNamedFieldKids) pending.Push((kids, fullName));
            }
        }
        return false;
    }

    private static IReadOnlyList<string> ReadCalculationOrder(PdfReadDocument document, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentSecurityInfo security = document.Security;
        Dictionary<int, PdfIndirectObject> objects = document.Objects;
        PdfDictionary catalog = RequireCatalog(objects, security);
        if (!catalog.Items.TryGetValue("AcroForm", out PdfObject? acroFormObject) || ResolveDictionary(objects, acroFormObject) is not PdfDictionary acroForm ||
            !acroForm.Items.TryGetValue("Fields", out PdfObject? fieldsObject) || ResolveArray(objects, fieldsObject) is not PdfArray fields ||
            !acroForm.Items.TryGetValue("CO", out PdfObject? orderObject) || ResolveArray(objects, orderObject) is not PdfArray order) return Array.Empty<string>();
        var editable = new List<EditableField>();
        CollectFields(objects, fields, null, null, editable, new HashSet<int>(), includeNonterminalFields: false, cancellationToken);
        var names = editable.Where(static field => field.Reference is PdfReference).ToDictionary(static field => ((PdfReference)field.Reference).ObjectNumber, static field => field.FullName);
        var result = new List<string>(order.Items.Count);
        for (int i = 0; i < order.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (order.Items[i] is not PdfReference reference || !names.TryGetValue(reference.ObjectNumber, out string? name)) throw new InvalidOperationException("AcroForm calculation order references an unreadable field.");
            result.Add(name);
        }
        return result.AsReadOnly();
    }

    private static void CollectFields(Dictionary<int, PdfIndirectObject> objects, PdfArray owner, string? parentName, string? inheritedType, List<EditableField> result, HashSet<int> visited, bool includeNonterminalFields, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        for (int i = 0; i < owner.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfObject fieldObject = owner.Items[i];
            if (fieldObject is not PdfReference reference || !visited.Add(reference.ObjectNumber)) throw new NotSupportedException("Transactional AcroForm editing requires an acyclic indirect field tree.");
            PdfDictionary field = RequireDictionary(objects, reference.ObjectNumber);
            string? partialName = ReadText(field, "T"); string? fullName = CombineName(parentName, partialName);
            string? fieldType = ReadName(field, "FT") ?? inheritedType;
            PdfArray? kids = field.Items.TryGetValue("Kids", out PdfObject? kidsObject) ? ResolveArray(objects, kidsObject) : null;
            bool hasNamedFieldKids = false;
            if (kids is not null) for (int k = 0; k < kids.Items.Count; k++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfDictionary? kid = ResolveDictionary(objects, kids.Items[k]);
                if (kid is not null && !string.IsNullOrEmpty(ReadText(kid, "T"))) { hasNamedFieldKids = true; break; }
            }
            if (kids is not null && hasNamedFieldKids) {
                if (includeNonterminalFields && !string.IsNullOrEmpty(fullName)) {
                    var subtreeWidgetNumbers = new List<int>(); var subtreeObjectNumbers = new List<int>();
                    CollectSubtreeObjects(objects, fieldObject, subtreeObjectNumbers, subtreeWidgetNumbers, new HashSet<int>(), cancellationToken);
                    result.Add(new EditableField(fullName!, fieldType, field, owner, fieldObject, subtreeWidgetNumbers.AsReadOnly(), subtreeObjectNumbers.AsReadOnly()));
                }
                CollectFields(objects, kids, fullName, fieldType, result, visited, includeNonterminalFields, cancellationToken);
                continue;
            }
            if (string.IsNullOrEmpty(fullName)) continue;
            var widgetNumbers = new List<int>(); var objectNumbers = new List<int>();
            CollectSubtreeObjects(objects, fieldObject, objectNumbers, widgetNumbers, new HashSet<int>(), cancellationToken);
            result.Add(new EditableField(fullName!, fieldType, field, owner, fieldObject, widgetNumbers.AsReadOnly(), objectNumbers.AsReadOnly()));
        }
    }

    private static void CollectSubtreeObjects(Dictionary<int, PdfIndirectObject> objects, PdfObject value, List<int> objectNumbers, List<int> widgetNumbers, HashSet<int> visited, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (value is not PdfReference reference || !visited.Add(reference.ObjectNumber)) return;
        objectNumbers.Add(reference.ObjectNumber);
        PdfDictionary field = RequireDictionary(objects, reference.ObjectNumber);
        if (string.Equals(ReadName(field, "Subtype"), "Widget", StringComparison.Ordinal)) widgetNumbers.Add(reference.ObjectNumber);
        if (field.Items.TryGetValue("Kids", out PdfObject? kidsObject) && ResolveArray(objects, kidsObject) is PdfArray kids)
            for (int i = 0; i < kids.Items.Count; i++) CollectSubtreeObjects(objects, kids.Items[i], objectNumbers, widgetNumbers, visited, cancellationToken);
    }

    private static PdfDictionary RequirePage(Dictionary<int, PdfIndirectObject> objects, int[] pageObjectNumbers, int pageNumber) {
        if (pageNumber < 1 || pageNumber > pageObjectNumbers.Length) throw new ArgumentOutOfRangeException(nameof(pageNumber), "Page number is outside the document.");
        return RequireDictionary(objects, pageObjectNumbers[pageNumber - 1]);
    }

    private static PdfDictionary RequireDictionary(Dictionary<int, PdfIndirectObject> objects, int objectNumber) {
        if (!objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect) || indirect.Value is not PdfDictionary dictionary) throw new InvalidOperationException("Required PDF dictionary object is missing: " + objectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture));
        return dictionary;
    }

    private static PdfReference CreateReference(Dictionary<int, PdfIndirectObject> objects, int objectNumber) {
        if (!objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect)) throw new InvalidOperationException("Required PDF object is missing.");
        return new PdfReference(indirect.ObjectNumber, indirect.Generation);
    }

    private static PdfDictionary? ResolveDictionary(Dictionary<int, PdfIndirectObject> objects, PdfObject? value) => PdfObjectLookup.Resolve(objects, value) as PdfDictionary;
    private static PdfArray? ResolveArray(Dictionary<int, PdfIndirectObject> objects, PdfObject? value) => PdfObjectLookup.Resolve(objects, value) as PdfArray;

    private static PdfArray EnsureAnnotationArray(Dictionary<int, PdfIndirectObject> objects, PdfDictionary page) {
        PdfArray? annots = page.Items.TryGetValue("Annots", out PdfObject? value) ? ResolveArray(objects, value) : null;
        if (annots is null) { annots = new PdfArray(); page.Items["Annots"] = annots; }
        return annots;
    }

    private static (PdfArray Owner, PdfReference? Parent, string PartialName) EnsureCreatedFieldOwner(
        Dictionary<int, PdfIndirectObject> objects,
        PdfArray fields,
        string fullName,
        ref int nextObjectNumber, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string[] components = fullName.Split('.');
        PdfArray owner = fields;
        PdfReference? parentReference = null;
        for (int componentIndex = 0; componentIndex < components.Length - 1; componentIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            string component = components[componentIndex];
            PdfReference? matchingReference = null;
            PdfDictionary? matchingDictionary = null;
            for (int fieldIndex = 0; fieldIndex < owner.Items.Count; fieldIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (owner.Items[fieldIndex] is not PdfReference candidateReference) {
                    throw new NotSupportedException("Transactional AcroForm editing requires an indirect field tree.");
                }
                PdfDictionary candidate = RequireDictionary(objects, candidateReference.ObjectNumber);
                if (!string.Equals(ReadText(candidate, "T"), component, StringComparison.Ordinal)) continue;
                if (matchingReference is not null) throw new InvalidOperationException("PDF contains duplicate partial form field names: " + component);
                matchingReference = candidateReference;
                matchingDictionary = candidate;
            }

            if (matchingReference is null || matchingDictionary is null) {
                int objectNumber = nextObjectNumber++;
                matchingReference = new PdfReference(objectNumber, 0);
                var parent = new PdfDictionary();
                parent.Items["T"] = new PdfStringObj(component, true);
                parent.Items["Kids"] = new PdfArray();
                if (parentReference is not null) parent.Items["Parent"] = parentReference;
                objects[objectNumber] = new PdfIndirectObject(objectNumber, 0, parent);
                owner.Items.Add(matchingReference);
                matchingDictionary = parent;
            } else {
                PdfArray? existingKids = matchingDictionary.Items.TryGetValue("Kids", out PdfObject? existingKidsObject)
                    ? ResolveArray(objects, existingKidsObject)
                    : null;
                bool hasNamedFieldKids = false;
                bool hasUnnamedWidgetKids = false;
                if (existingKids is not null) {
                    for (int kidIndex = 0; kidIndex < existingKids.Items.Count; kidIndex++) {
                        cancellationToken.ThrowIfCancellationRequested();
                        PdfDictionary? kid = ResolveDictionary(objects, existingKids.Items[kidIndex]);
                        if (kid is null) continue;
                        if (!string.IsNullOrEmpty(ReadText(kid, "T"))) {
                            hasNamedFieldKids = true;
                            break;
                        }
                        if (string.Equals(ReadName(kid, "Subtype"), "Widget", StringComparison.Ordinal)) {
                            hasUnnamedWidgetKids = true;
                        }
                    }
                }
                if (string.Equals(ReadName(matchingDictionary, "Subtype"), "Widget", StringComparison.Ordinal) ||
                    hasUnnamedWidgetKids ||
                    (ReadInheritedFieldType(objects, matchingDictionary, cancellationToken) is not null && !hasNamedFieldKids)) {
                    throw new ArgumentException("PDF form field path collides with an existing terminal field: " + component, nameof(fullName));
                }
            }

            PdfArray? kids = matchingDictionary.Items.TryGetValue("Kids", out PdfObject? kidsObject)
                ? ResolveArray(objects, kidsObject)
                : null;
            if (kids is null) {
                kids = new PdfArray();
                matchingDictionary.Items["Kids"] = kids;
            }
            owner = kids;
            parentReference = matchingReference;
        }
        return (owner, parentReference, components[components.Length - 1]);
    }

    private static int PreflightCreatedFieldPath(
        Dictionary<int, PdfIndirectObject> objects,
        PdfArray fields,
        string fullName,
        int currentFieldNodeCount,
        PdfReadLimits limits, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string[] components = fullName.Split('.');
        if (components.Length > limits.MaxFormFieldDepth) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxFormFieldDepth), limits.MaxFormFieldDepth, components.Length);
        }

        int missingParents = CountMissingCreatedFieldParents(objects, fields, components, cancellationToken);
        int addedFieldNodes = missingParents + 1;
        long finalFieldNodeCount = (long)currentFieldNodeCount + addedFieldNodes;
        if (finalFieldNodeCount > limits.MaxFormFields) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxFormFields), limits.MaxFormFields, finalFieldNodeCount);
        }

        int maximumObjects = limits.GetMaxIndirectObjectsAfterLoading(objects.Count);
        long minimumFinalObjectCount = (long)objects.Count + addedFieldNodes;
        if (minimumFinalObjectCount > maximumObjects) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxIndirectObjects), maximumObjects, minimumFinalObjectCount);
        }
        return addedFieldNodes;
    }

    private static int CountMissingCreatedFieldParents(
        Dictionary<int, PdfIndirectObject> objects,
        PdfArray fields,
        string[] components, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfArray owner = fields;
        for (int componentIndex = 0; componentIndex < components.Length - 1; componentIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfDictionary? matchingDictionary = null;
            for (int fieldIndex = 0; fieldIndex < owner.Items.Count; fieldIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (owner.Items[fieldIndex] is not PdfReference candidateReference) {
                    throw new NotSupportedException("Transactional AcroForm editing requires an indirect field tree.");
                }
                PdfDictionary candidate = RequireDictionary(objects, candidateReference.ObjectNumber);
                if (!string.Equals(ReadText(candidate, "T"), components[componentIndex], StringComparison.Ordinal)) continue;
                if (matchingDictionary is not null) {
                    throw new InvalidOperationException("PDF contains duplicate partial form field names: " + components[componentIndex]);
                }
                matchingDictionary = candidate;
            }
            if (matchingDictionary is null) return components.Length - componentIndex - 1;
            owner = matchingDictionary.Items.TryGetValue("Kids", out PdfObject? kidsObject) &&
                    ResolveArray(objects, kidsObject) is PdfArray kids
                ? kids
                : new PdfArray();
        }
        return 0;
    }

    private static int CountFormFieldNodes(
        Dictionary<int, PdfIndirectObject> objects,
        PdfArray fields,
        PdfReadLimits limits, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var visitedReferences = new HashSet<(int ObjectNumber, int Generation)>();
        var visitedDictionaries = new HashSet<PdfDictionary>();
        int count = 0;
        for (int index = 0; index < fields.Items.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            CountFormFieldNode(objects, fields.Items[index], depth: 1, limits, visitedReferences, visitedDictionaries, ref count, cancellationToken);
        }
        return count;
    }

    private static void CountFormFieldNode(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject fieldObject,
        int depth,
        PdfReadLimits limits,
        HashSet<(int ObjectNumber, int Generation)> visitedReferences,
        HashSet<PdfDictionary> visitedDictionaries,
        ref int count, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > limits.MaxFormFieldDepth) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxFormFieldDepth), limits.MaxFormFieldDepth, depth);
        }
        if (fieldObject is PdfReference reference &&
            !visitedReferences.Add((reference.ObjectNumber, reference.Generation))) return;
        if (PdfObjectLookup.Resolve(objects, fieldObject) is not PdfDictionary field ||
            !visitedDictionaries.Add(field)) return;
        count++;
        if (count > limits.MaxFormFields) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxFormFields), limits.MaxFormFields, count);
        }
        if (!field.Items.TryGetValue("Kids", out PdfObject? kidsObject) ||
            ResolveArray(objects, kidsObject) is not PdfArray kids) return;
        for (int index = 0; index < kids.Items.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfDictionary? kid = ResolveDictionary(objects, kids.Items[index]);
            if (kid != null &&
                string.Equals(ReadName(kid, "Subtype"), "Widget", StringComparison.Ordinal) &&
                string.IsNullOrEmpty(ReadText(kid, "T"))) continue;
            CountFormFieldNode(objects, kids.Items[index], depth + 1, limits, visitedReferences, visitedDictionaries, ref count, cancellationToken);
        }
    }

    private static void RemoveWidgetReferences(Dictionary<int, PdfIndirectObject> objects, HashSet<int> widgetNumbers, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        foreach (PdfIndirectObject indirect in objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (indirect.Value is not PdfDictionary page || !string.Equals(ReadName(page, "Type"), "Page", StringComparison.Ordinal) || !page.Items.TryGetValue("Annots", out PdfObject? annotsObject) || ResolveArray(objects, annotsObject) is not PdfArray annots) continue;
            for (int i = annots.Items.Count - 1; i >= 0; i--) {
                cancellationToken.ThrowIfCancellationRequested();
                if (annots.Items[i] is PdfReference reference && widgetNumbers.Contains(reference.ObjectNumber)) annots.Items.RemoveAt(i);
            }
            if (annots.Items.Count == 0) page.Items.Remove("Annots");
        }
    }

    private static void FilterReferenceArray(Dictionary<int, PdfIndirectObject> objects, PdfDictionary owner, string key, HashSet<int> removed, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!owner.Items.TryGetValue(key, out PdfObject? value) || ResolveArray(objects, value) is not PdfArray array) return;
        for (int i = array.Items.Count - 1; i >= 0; i--) {
            cancellationToken.ThrowIfCancellationRequested();
            if (array.Items[i] is PdfReference reference && removed.Contains(reference.ObjectNumber)) array.Items.RemoveAt(i);
        }
        if (array.Items.Count == 0) owner.Items.Remove(key);
    }

    private static void RemoveEmptyParents(Dictionary<int, PdfIndirectObject> objects, PdfArray owner, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        for (int i = owner.Items.Count - 1; i >= 0; i--) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfDictionary? field = ResolveDictionary(objects, owner.Items[i]);
            if (field is null || !field.Items.TryGetValue("Kids", out PdfObject? kidsObject) || ResolveArray(objects, kidsObject) is not PdfArray kids) continue;
            RemoveEmptyParents(objects, kids, cancellationToken);
            if (kids.Items.Count == 0 && !string.Equals(ReadName(field, "Subtype"), "Widget", StringComparison.Ordinal)) owner.Items.RemoveAt(i);
        }
    }

    private static PdfArray CreateRectangle(double x1, double y1, double x2, double y2) { var result = new PdfArray(); result.Items.Add(new PdfNumber(x1)); result.Items.Add(new PdfNumber(y1)); result.Items.Add(new PdfNumber(x2)); result.Items.Add(new PdfNumber(y2)); return result; }

    private static string? ReadInheritedFieldType(Dictionary<int, PdfIndirectObject> objects, PdfDictionary field, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var visited = new HashSet<PdfDictionary>();
        PdfDictionary? current = field;
        while (current is not null && visited.Add(current)) {
            cancellationToken.ThrowIfCancellationRequested();
            string? fieldType = ReadName(current, "FT");
            if (fieldType is not null) return fieldType;
            current = current.Items.TryGetValue("Parent", out PdfObject? parentObject)
                ? ResolveDictionary(objects, parentObject)
                : null;
        }
        return null;
    }
    private static PdfArray CreateStringArray(IReadOnlyList<string> values) { var result = new PdfArray(); for (int i = 0; i < values.Count; i++) result.Items.Add(new PdfStringObj(values[i], true)); return result; }
    private static string? ReadText(PdfDictionary dictionary, string key) => dictionary.Items.TryGetValue(key, out PdfObject? value) && value is PdfStringObj text ? text.Value : null;
    private static string? ReadName(PdfDictionary dictionary, string key) => dictionary.Items.TryGetValue(key, out PdfObject? value) && value is PdfName name ? name.Name : null;
    private static string? ReadSimpleValue(PdfDictionary dictionary) => dictionary.Items.TryGetValue("V", out PdfObject? value) ? value is PdfStringObj text ? text.Value : value is PdfName name ? name.Name : null : null;

    private static string? ReadInheritedSimpleValue(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary dictionary, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var visited = new HashSet<int>();
        PdfDictionary? current = dictionary;
        while (current != null) {
            cancellationToken.ThrowIfCancellationRequested();
            string? value = ReadSimpleValue(current);
            if (value != null || current.Items.ContainsKey("V")) return value;
            if (!current.Items.TryGetValue("Parent", out PdfObject? parentObject)) return null;
            if (parentObject is PdfReference reference && !visited.Add(reference.ObjectNumber)) return null;
            current = PdfObjectLookup.Resolve(objects, parentObject) as PdfDictionary;
        }
        return null;
    }
    private static string? CombineName(string? parent, string? partial) => string.IsNullOrEmpty(partial) ? parent : string.IsNullOrEmpty(parent) ? partial : parent + "." + partial;
    private static string ParentName(string name) { int index = name.LastIndexOf('.'); return index < 0 ? string.Empty : name.Substring(0, index); }
    private static string LeafName(string name) { int index = name.LastIndexOf('.'); return index < 0 ? name : name.Substring(index + 1); }
    private static string GetFieldType(PdfFormFieldCreationKind kind) => kind == PdfFormFieldCreationKind.Text ? "Tx" : kind == PdfFormFieldCreationKind.Choice ? "Ch" : kind == PdfFormFieldCreationKind.Signature ? "Sig" : "Btn";
    private static string GetTabOrderName(PdfPageTabOrder order) => order == PdfPageTabOrder.Row ? "R" : order == PdfPageTabOrder.Column ? "C" : order == PdfPageTabOrder.Structure ? "S" : "A";

    private static void SetFieldValue(PdfDictionary field, string fieldType, string? value, string checkedName, bool setAppearanceState) {
        if (string.Equals(fieldType, "Sig", StringComparison.Ordinal)) return;
        if (string.Equals(fieldType, "Btn", StringComparison.Ordinal)) {
            string state = IsChecked(value, checkedName) ? checkedName : "Off"; field.Items["V"] = new PdfName(state); if (setAppearanceState) field.Items["AS"] = new PdfName(state); return;
        }
        field.Items["V"] = new PdfStringObj(value ?? string.Empty, true);
    }

    private static void SetDefaultValue(PdfDictionary field, string? fieldType, string? value, string checkedName, bool normalizeButtonValue) {
        if (value is null) { field.Items.Remove("DV"); return; }
        field.Items["DV"] = string.Equals(fieldType, "Btn", StringComparison.Ordinal) ? new PdfName(normalizeButtonValue ? IsChecked(value, checkedName) ? checkedName : "Off" : value) : new PdfStringObj(value, true);
    }

    private static bool IsChecked(string? value, string checkedName) => string.Equals(value, checkedName, StringComparison.Ordinal) || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) || string.Equals(value, "1", StringComparison.Ordinal);

    private static void ValidateCreateOptions(PdfFormFieldCreateOptions options, int pageCount) {
        Guard.NotNullOrWhiteSpace(options.Name, nameof(options.Name));
        if (options.Kind < PdfFormFieldCreationKind.Text || options.Kind > PdfFormFieldCreationKind.PushButton) throw new ArgumentOutOfRangeException(nameof(options), "Field kind is not supported.");
        if (options.PageNumber < 1 || options.PageNumber > pageCount) throw new ArgumentOutOfRangeException(nameof(options), "Page number is outside the document.");
        if (!IsFinite(options.X) || !IsFinite(options.Y) || !IsFinite(options.Width) || !IsFinite(options.Height) ||
            options.Width <= 0D || options.Height <= 0D ||
            !IsFinite(options.X + options.Width) || !IsFinite(options.Y + options.Height)) {
            throw new ArgumentOutOfRangeException(nameof(options), "Field rectangle must contain finite coordinates, positive dimensions, and finite edges.");
        }
        string[] nameComponents = options.Name.Split('.');
        if (nameComponents.Any(static component => component.Length == 0)) throw new ArgumentException("Field names cannot contain empty path components.", nameof(options));
        if (!IsFinite(options.FontSize) || options.FontSize <= 0D) throw new ArgumentOutOfRangeException(nameof(options), "Field font size must be a positive finite number.");
        if (options.JavaScript is not null && options.Kind == PdfFormFieldCreationKind.Signature) throw new ArgumentException("Signature fields do not support widget JavaScript authoring.", nameof(options));
        if (options.Kind == PdfFormFieldCreationKind.Signature && options.DefaultValue is not null) throw new ArgumentException("Signature fields do not support default values.", nameof(options));
        if (options.Kind == PdfFormFieldCreationKind.PushButton && string.IsNullOrWhiteSpace(options.Caption)) throw new ArgumentException("Push-button caption cannot be empty.", nameof(options));
        if (options.Kind == PdfFormFieldCreationKind.CheckBox && (options.FieldFlags & (FieldFlagRadio | FieldFlagPushButton)) != 0) throw new ArgumentException("Check-box fields cannot declare radio or push-button flags.", nameof(options));
        if (options.Kind == PdfFormFieldCreationKind.RadioButtonGroup && (options.FieldFlags & FieldFlagPushButton) != 0) throw new ArgumentException("Radio-button fields cannot declare the push-button flag.", nameof(options));
        if (options.Kind == PdfFormFieldCreationKind.PushButton && (options.FieldFlags & FieldFlagRadio) != 0) throw new ArgumentException("Push-button fields cannot declare the radio-button flag.", nameof(options));
        if (options.Kind == PdfFormFieldCreationKind.CheckBox) ValidateButtonStateName(options.CheckedValueName, "Check-box selected value");
        if (options.Kind == PdfFormFieldCreationKind.Choice || options.Kind == PdfFormFieldCreationKind.RadioButtonGroup) {
            ValidateCreateOptionsList(options);
        }
        if (options.Kind == PdfFormFieldCreationKind.RadioButtonGroup) {
            if (!IsFinite(options.RadioButtonSize) || options.RadioButtonSize <= 0D) throw new ArgumentOutOfRangeException(nameof(options), "Radio-button size must be a positive finite number.");
            if (!IsFinite(options.RadioButtonGap) || options.RadioButtonGap < 0D) throw new ArgumentOutOfRangeException(nameof(options), "Radio-button gap must be a non-negative finite number.");
            if (options.Width <= options.RadioButtonSize + PdfRadioButtonLayout.GetLabelGap(options.RadioButtonSize)) throw new ArgumentException("Radio-button width must leave space for visible option labels.", nameof(options));
            double requiredHeight = options.ChoiceOptions.Count * options.RadioButtonSize + Math.Max(0, options.ChoiceOptions.Count - 1) * options.RadioButtonGap;
            if (requiredHeight > options.Height) throw new ArgumentException("Radio-button widgets do not fit inside the requested field rectangle.", nameof(options));
            string selected = ResolveInitialValue(options);
            if (!options.ChoiceOptions.Contains(selected, StringComparer.Ordinal)) throw new ArgumentException("Radio-button value must match one of the provided options.", nameof(options));
            if (options.DefaultValue is not null && !options.ChoiceOptions.Contains(options.DefaultValue, StringComparer.Ordinal)) throw new ArgumentException("Radio-button default value must match one of the provided options.", nameof(options));
        }
        if (options.Kind == PdfFormFieldCreationKind.Choice) {
            bool isComboBox = IsChoiceComboBox(options);
            bool isEditableChoice = IsEditableChoice(options);
            if (isEditableChoice && !isComboBox) throw new ArgumentException("Editable choice fields must be combo boxes.", nameof(options));
            if (isComboBox && (options.FieldFlags & FieldFlagMultiSelect) != 0) throw new ArgumentException("Combo-box choice fields cannot also be multi-select fields.", nameof(options));
            if (!string.IsNullOrEmpty(options.Value) && !isEditableChoice && !options.ChoiceOptions.Contains(options.Value, StringComparer.Ordinal)) throw new ArgumentException("Choice value must match one of the provided options.", nameof(options));
            if (options.DefaultValue is not null && !isEditableChoice && !options.ChoiceOptions.Contains(options.DefaultValue, StringComparer.Ordinal)) throw new ArgumentException("Choice default value must match one of the provided options.", nameof(options));
        }
        int fieldFlags = GetCreateFieldFlags(options);
        if (options.Kind == PdfFormFieldCreationKind.Text &&
            (fieldFlags & FieldFlagFileSelect) != 0 &&
            (fieldFlags & (FieldFlagMultiline | FieldFlagPassword)) != 0) {
            throw new ArgumentException("PDF file-select text fields cannot also be multiline or password fields.", nameof(options));
        }
        bool requestsComb = options.Style?.IsComb == true || (options.FieldFlags & FieldFlagComb) != 0;
        if (requestsComb &&
            (options.Kind != PdfFormFieldCreationKind.Text ||
             options.Style?.MaxLength is null ||
             (fieldFlags & (FieldFlagMultiline | FieldFlagPassword | FieldFlagFileSelect)) != 0)) {
            throw new ArgumentException("PDF comb text fields require MaxLength and cannot also be multiline, password, or file-select fields.", nameof(options));
        }
        if (options.Kind == PdfFormFieldCreationKind.Text && options.Style?.MaxLength is int maximumLength &&
            (PdfUnicodeScalarAnalysis.CountScalars(options.Value ?? string.Empty) > maximumLength ||
             PdfUnicodeScalarAnalysis.CountScalars(options.DefaultValue ?? string.Empty) > maximumLength)) {
            throw new ArgumentException("Text field values and default values cannot exceed MaxLength.", nameof(options));
        }
    }

    private static void ValidateCreateOptionsList(PdfFormFieldCreateOptions options) {
        if (options.ChoiceOptions is null) throw new ArgumentException("Choice options cannot be null.", nameof(options));
        if (options.Kind == PdfFormFieldCreationKind.RadioButtonGroup && options.ChoiceOptions.Count == 0) throw new ArgumentException("Radio fields require at least one option.", nameof(options));
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 0; i < options.ChoiceOptions.Count; i++) {
            string option = options.ChoiceOptions[i];
            if (string.IsNullOrWhiteSpace(option) || !seen.Add(option)) throw new ArgumentException("Choice and radio options must be non-empty and unique.", nameof(options));
            if (options.Kind == PdfFormFieldCreationKind.RadioButtonGroup) ValidateButtonStateName(option, "Radio-button option");
        }
    }

    private static void ValidateButtonStateName(string value, string description) {
        Guard.NotNullOrWhiteSpace(value, nameof(value));
        if (string.Equals(value, "Off", StringComparison.Ordinal)) throw new ArgumentException(description + " cannot be Off.", nameof(value));
        for (int i = 0; i < value.Length; i++) if (value[i] < 0x20 || value[i] > 0x7E) throw new ArgumentException(description + " must contain only printable ASCII PDF name characters.", nameof(value));
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
