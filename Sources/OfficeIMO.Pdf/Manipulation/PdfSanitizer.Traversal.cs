namespace OfficeIMO.Pdf;

internal static partial class PdfSanitizer {
    private static readonly HashSet<string> RichAnnotationSubtypes = new HashSet<string>(StringComparer.Ordinal) {
        "RichMedia", "Movie", "Sound", "Screen", "3D", "FileAttachment"
    };

    internal static bool IsRichAnnotationSubtype(string subtype) => RichAnnotationSubtypes.Contains(subtype);

    private static IReadOnlyList<PdfSanitizationFinding> Scan(
        Dictionary<int, PdfIndirectObject> objects,
        PdfSanitizationOptions policy,
        PdfReadLimits readLimits) {
        var findings = new List<PdfSanitizationFinding>();
        var namedJavaScriptScan = new PdfSanitizerNamedJavaScriptScan(
            readLimits.MaxNameTreeDepth,
            readLimits.MaxNameTreeNodes,
            readLimits.GetMaxIndirectObjectsAfterLoading(objects.Count));
        foreach (KeyValuePair<int, PdfIndirectObject> item in objects.OrderBy(static item => item.Key)) {
            policy.CancellationToken.ThrowIfCancellationRequested();
            ScanObject(
                objects,
                item.Value.Value,
                policy,
                item.Key,
                "Object[" + item.Key + "]",
                findings,
                namedJavaScriptScan);
        }

        return findings.Count == 0 ? Array.Empty<PdfSanitizationFinding>() : findings.AsReadOnly();
    }

    private static void ScanObject(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject value,
        PdfSanitizationOptions policy,
        int objectNumber,
        string path,
        List<PdfSanitizationFinding> findings,
        PdfSanitizerNamedJavaScriptScan namedJavaScriptScan) {
        policy.CancellationToken.ThrowIfCancellationRequested();
        if (value is PdfStream stream) {
            ScanDictionary(objects, stream.Dictionary, policy, objectNumber, path, findings, namedJavaScriptScan);
        } else if (value is PdfDictionary dictionary) {
            ScanDictionary(objects, dictionary, policy, objectNumber, path, findings, namedJavaScriptScan);
        } else if (value is PdfArray array) {
            for (int i = 0; i < array.Items.Count; i++) {
                if (array.Items[i] is not PdfReference) {
                    ScanObject(objects, array.Items[i], policy, objectNumber, path + "[" + i + "]", findings, namedJavaScriptScan);
                }
            }
        }
    }

    private static void ScanDictionary(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary dictionary,
        PdfSanitizationOptions policy,
        int objectNumber,
        string path,
        List<PdfSanitizationFinding> findings,
        PdfSanitizerNamedJavaScriptScan namedJavaScriptScan) {
        policy.CancellationToken.ThrowIfCancellationRequested();
        if (TryGetForbiddenAction(objects, dictionary, policy, out PdfSanitizationFindingKind findingKind, out PdfSanitizationActionKind actionKind, out string? actionDetail)) {
            findings.Add(new PdfSanitizationFinding(findingKind, objectNumber, path, actionDetail!, actionKind));
        }

        if (IsRichAnnotation(objects, dictionary, policy, out string? annotationSubtype)) {
            findings.Add(new PdfSanitizationFinding(PdfSanitizationFindingKind.RichMedia, objectNumber, path, annotationSubtype!));
        }

        foreach (KeyValuePair<string, PdfObject> item in dictionary.Items) {
            policy.CancellationToken.ThrowIfCancellationRequested();
            string itemPath = path + "/" + item.Key;
            if (policy.ShouldRemoveEmbeddedFiles && (item.Key == "EmbeddedFiles" || item.Key == "AF" || item.Key == "EF")) {
                findings.Add(new PdfSanitizationFinding(PdfSanitizationFindingKind.EmbeddedFile, objectNumber, itemPath, item.Key));
            }

            if (item.Key == "JavaScript" &&
                policy.ShouldRemoveAction("JavaScript") &&
                !ContainsSelectedJavaScriptAction(
                    objects,
                    item.Value,
                    policy,
                    namedJavaScriptScan)) {
                findings.Add(new PdfSanitizationFinding(
                    PdfSanitizationFindingKind.ActiveAction,
                    objectNumber,
                    itemPath,
                    "JavaScript",
                    PdfSanitizationActionKind.JavaScript));
            }

            if (item.Key == "URI" && Resolve(objects, item.Value) is PdfDictionary uriDictionary &&
                TryGetString(objects, uriDictionary, "Base", out string? baseUri) && policy.ShouldRemoveCatalogUriBase(baseUri!)) {
                PdfSanitizationFindingKind uriFindingKind = policy.ActionKindsToRemove.HasValue
                    ? PdfSanitizationFindingKind.ActiveAction
                    : PdfSanitizationFindingKind.UnsafeUri;
                findings.Add(new PdfSanitizationFinding(uriFindingKind, objectNumber, itemPath + "/Base", baseUri!, PdfSanitizationActionKind.Uri));
            }

            if (item.Value is not PdfReference) {
                ScanObject(objects, item.Value, policy, objectNumber, itemPath, findings, namedJavaScriptScan);
            }
        }
    }

    /// <returns>The structure references removed with the selected annotations, for the preservation proof.</returns>
    private static PdfStructureTreePruning SanitizeObjectGraph(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDocumentSecurityInfo security,
        PdfSanitizationOptions policy,
        int maximumActionDepth,
        int maximumActionNodes) {
        policy.CancellationToken.ThrowIfCancellationRequested();
        HashSet<PdfDictionary> selectedAnnotations = CollectSelectedAnnotations(objects, policy);
        // A tagged file refers to its annotations from the structure tree; read their StructParent keys before they are cleared.
        int[] selectedAnnotationObjects = objects
            .Where(item => item.Value.Value is PdfDictionary dictionary && selectedAnnotations.Contains(dictionary))
            .Select(static item => item.Key)
            .ToArray();
        PdfStructureTreePruning pruning = PdfStructureTreeAnnotationPruner.RemoveAnnotationReferences(objects, selectedAnnotationObjects, policy.CancellationToken);
        HashSet<PdfDictionary> selectedFileSpecifications = CollectSelectedFileSpecifications(objects, policy);
        SanitizeDocumentContainers(objects, security, policy);
        NeutralizeSelectedPayloadObjects(objects, policy);
        foreach (PdfDictionary fileSpecification in selectedFileSpecifications) fileSpecification.Items.Clear();
        var actionBudget = new PdfSanitizerActionBudget(maximumActionNodes);
        foreach (PdfIndirectObject item in objects.Values.OrderBy(static item => item.ObjectNumber)) {
            policy.CancellationToken.ThrowIfCancellationRequested();
            SanitizeObject(objects, item.Value, policy, maximumActionDepth, actionBudget, selectedAnnotations);
        }

        foreach (PdfDictionary annotation in selectedAnnotations) annotation.Items.Clear();

        foreach (PdfIndirectObject item in objects.Values.OrderBy(static item => item.ObjectNumber)) {
            policy.CancellationToken.ThrowIfCancellationRequested();
            RemoveEmptyContainers(objects, item.Value);
        }
        return pruning;
    }

    private static void SanitizeObject(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject value,
        PdfSanitizationOptions policy,
        int maximumActionDepth,
        PdfSanitizerActionBudget actionBudget,
        HashSet<PdfDictionary> selectedAnnotations) {
        policy.CancellationToken.ThrowIfCancellationRequested();
        if (value is PdfStream stream) {
            SanitizeDictionary(objects, stream.Dictionary, policy, maximumActionDepth, actionBudget, selectedAnnotations);
        } else if (value is PdfDictionary dictionary) {
            SanitizeDictionary(objects, dictionary, policy, maximumActionDepth, actionBudget, selectedAnnotations);
        } else if (value is PdfArray array) {
            for (int i = 0; i < array.Items.Count; i++) {
                if (array.Items[i] is not PdfReference) {
                    SanitizeObject(objects, array.Items[i], policy, maximumActionDepth, actionBudget, selectedAnnotations);
                }
            }
        }
    }

    private static void SanitizeDictionary(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary dictionary,
        PdfSanitizationOptions policy,
        int maximumActionDepth,
        PdfSanitizerActionBudget actionBudget,
        HashSet<PdfDictionary> selectedAnnotations) {
        if (policy.ShouldRemoveAction("JavaScript")) {
            dictionary.Items.Remove("JavaScript");
        }

        if (policy.ShouldRemoveEmbeddedFiles) {
            dictionary.Items.Remove("EmbeddedFiles");
            dictionary.Items.Remove("AF");
            dictionary.Items.Remove("EF");
        }
        if (policy.ShouldRemoveOptionalContent) {
            RemoveOptionalContentAssociation(objects, dictionary);
        }
        bool actionTraversalAlreadyNormalized = actionBudget.WasNormalized(dictionary);

        if (dictionary.Items.TryGetValue("Annots", out PdfObject? annotationsObject) &&
            Resolve(objects, annotationsObject) is PdfArray annotations) {
            FilterAnnotations(objects, annotations, selectedAnnotations);
        }

        string[] keys = dictionary.Items.Keys.ToArray();
        for (int i = 0; i < keys.Length; i++) {
            string key = keys[i];
            if (!dictionary.Items.TryGetValue(key, out PdfObject? item)) {
                continue;
            }
            if (actionTraversalAlreadyNormalized && string.Equals(key, "Next", StringComparison.Ordinal)) continue;

            PdfObject? resolved = Resolve(objects, item);
            if (resolved is PdfDictionary action && TryGetForbiddenAction(objects, action, policy, out _, out _, out _)) {
                List<PdfDictionary> retained = action.Items.TryGetValue("Next", out PdfObject? next)
                    ? CollectRetainedActions(objects, next, policy, maximumActionDepth, 0, new HashSet<(int ObjectNumber, int Generation)>(), actionBudget)
                    : new List<PdfDictionary>();
                if (retained.Count == 0) {
                    dictionary.Items.Remove(key);
                } else {
                    PdfDictionary promoted = CreatePromotedActionRoot(retained);
                    SanitizeNormalizedActionDictionary(objects, promoted, policy, maximumActionDepth, actionBudget, selectedAnnotations);
                    dictionary.Items[key] = promoted;
                }
                continue;
            }

            if (key == "Next" && resolved is PdfArray nextActions) {
                FilterActions(objects, nextActions, policy, maximumActionDepth, actionBudget);
                SanitizeNormalizedActionArray(objects, nextActions, policy, maximumActionDepth, actionBudget, selectedAnnotations);
                continue;
            }

            if (key == "URI" && resolved is PdfDictionary uriDictionary &&
                TryGetString(objects, uriDictionary, "Base", out string? baseUri) && policy.ShouldRemoveCatalogUriBase(baseUri!)) {
                uriDictionary.Items.Remove("Base");
            }

            if (item is not PdfReference) {
                SanitizeObject(objects, item, policy, maximumActionDepth, actionBudget, selectedAnnotations);
            }
        }
    }

    private static void SanitizeNormalizedActionArray(
        Dictionary<int, PdfIndirectObject> objects,
        PdfArray actions,
        PdfSanitizationOptions policy,
        int maximumActionDepth,
        PdfSanitizerActionBudget actionBudget,
        HashSet<PdfDictionary> selectedAnnotations) {
        for (int i = 0; i < actions.Items.Count; i++) {
            policy.CancellationToken.ThrowIfCancellationRequested();
            if (actions.Items[i] is PdfDictionary action) {
                SanitizeNormalizedActionDictionary(objects, action, policy, maximumActionDepth, actionBudget, selectedAnnotations);
            }
        }
    }

    private static void SanitizeNormalizedActionDictionary(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary action,
        PdfSanitizationOptions policy,
        int maximumActionDepth,
        PdfSanitizerActionBudget actionBudget,
        HashSet<PdfDictionary> selectedAnnotations) {
        policy.CancellationToken.ThrowIfCancellationRequested();
        if (action.Items.TryGetValue("Next", out PdfObject? nextObject)) {
            if (nextObject is PdfDictionary nextAction) {
                SanitizeNormalizedActionDictionary(objects, nextAction, policy, maximumActionDepth, actionBudget, selectedAnnotations);
            } else if (nextObject is PdfArray nextActions) {
                SanitizeNormalizedActionArray(objects, nextActions, policy, maximumActionDepth, actionBudget, selectedAnnotations);
            }
        }

        foreach (KeyValuePair<string, PdfObject> item in action.Items.ToArray()) {
            if (string.Equals(item.Key, "Next", StringComparison.Ordinal) || item.Value is PdfReference) continue;
            SanitizeObject(objects, item.Value, policy, maximumActionDepth, actionBudget, selectedAnnotations);
        }
    }

    private static List<PdfDictionary> CollectRetainedActions(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject actionObject,
        PdfSanitizationOptions policy,
        int maximumDepth,
        int depth,
        HashSet<(int ObjectNumber, int Generation)> pathReferences,
        PdfSanitizerActionBudget actionBudget) {
        policy.CancellationToken.ThrowIfCancellationRequested();
        if (depth > maximumDepth) throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxObjectNestingDepth), maximumDepth, depth);

        if (actionObject is PdfReference reference) {
            var key = (reference.ObjectNumber, reference.Generation);
            if (!pathReferences.Add(key) || !PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject? indirect)) return new List<PdfDictionary>();
            var nextPath = new HashSet<(int ObjectNumber, int Generation)>(pathReferences);
            return CollectRetainedActions(objects, indirect.Value, policy, maximumDepth, depth + 1, nextPath, actionBudget);
        }

        if (actionObject is PdfArray array) {
            var retained = new List<PdfDictionary>();
            for (int i = 0; i < array.Items.Count; i++) {
                retained.AddRange(CollectRetainedActions(objects, array.Items[i], policy, maximumDepth, depth + 1, new HashSet<(int ObjectNumber, int Generation)>(pathReferences), actionBudget));
            }
            return retained;
        }

        if (actionObject is not PdfDictionary action) return new List<PdfDictionary>();
        actionBudget.Consume();
        List<PdfDictionary> children = action.Items.TryGetValue("Next", out PdfObject? nextObject)
            ? CollectRetainedActions(objects, nextObject, policy, maximumDepth, depth + 1, new HashSet<(int ObjectNumber, int Generation)>(pathReferences), actionBudget)
            : new List<PdfDictionary>();
        action.Items.Remove("Next");
        AttachNextActions(action, children);
        actionBudget.MarkNormalized(action);
        if (TryGetForbiddenAction(objects, action, policy, out _, out _, out _)) return children;

        var clone = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> item in action.Items) {
            if (!string.Equals(item.Key, "Next", StringComparison.Ordinal)) clone.Items[item.Key] = item.Value;
        }
        AttachNextActions(clone, children);
        return new List<PdfDictionary> { clone };
    }

    private static PdfDictionary CreatePromotedActionRoot(List<PdfDictionary> retained) {
        PdfDictionary root = retained[0];
        if (retained.Count == 1) return root;
        var siblings = new List<PdfDictionary>(retained.Count - 1);
        for (int i = 1; i < retained.Count; i++) siblings.Add(retained[i]);
        AppendNextActions(root, siblings);
        return root;
    }

    private static void AttachNextActions(PdfDictionary action, List<PdfDictionary> nextActions) {
        if (nextActions.Count == 0) return;
        if (nextActions.Count == 1) {
            action.Items["Next"] = nextActions[0];
            return;
        }
        var array = new PdfArray();
        for (int i = 0; i < nextActions.Count; i++) array.Items.Add(nextActions[i]);
        action.Items["Next"] = array;
    }

    private static void AppendNextActions(PdfDictionary action, List<PdfDictionary> additionalActions) {
        if (additionalActions.Count == 0) return;
        if (!action.Items.TryGetValue("Next", out PdfObject? existing)) {
            AttachNextActions(action, additionalActions);
            return;
        }
        var combined = new PdfArray();
        if (existing is PdfArray existingArray) {
            for (int i = 0; i < existingArray.Items.Count; i++) combined.Items.Add(existingArray.Items[i]);
        } else {
            combined.Items.Add(existing);
        }
        for (int i = 0; i < additionalActions.Count; i++) combined.Items.Add(additionalActions[i]);
        action.Items["Next"] = combined;
    }

    private static void FilterActions(
        Dictionary<int, PdfIndirectObject> objects,
        PdfArray actions,
        PdfSanitizationOptions policy,
        int maximumActionDepth,
        PdfSanitizerActionBudget actionBudget) {
        var retained = new List<PdfDictionary>();
        for (int i = 0; i < actions.Items.Count; i++) {
            retained.AddRange(CollectRetainedActions(
                objects,
                actions.Items[i],
                policy,
                maximumActionDepth,
                depth: 0,
                new HashSet<(int ObjectNumber, int Generation)>(),
                actionBudget));
        }
        actions.Items.Clear();
        for (int i = 0; i < retained.Count; i++) actions.Items.Add(retained[i]);
    }

    private sealed class PdfSanitizerActionBudget {
        private readonly int _limit;
        private readonly HashSet<PdfDictionary> _normalizedActions = new();
        private int _count;

        internal PdfSanitizerActionBudget(int limit) {
            _limit = limit;
        }

        internal void Consume() {
            _count++;
            if (_count > _limit) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxIndirectObjects), _limit, _count);
            }
        }

        internal void MarkNormalized(PdfDictionary action) => _normalizedActions.Add(action);

        internal bool WasNormalized(PdfDictionary action) => _normalizedActions.Contains(action);
    }

    private static void FilterAnnotations(
        Dictionary<int, PdfIndirectObject> objects,
        PdfArray annotations,
        HashSet<PdfDictionary> selectedAnnotations) {
        for (int i = annotations.Items.Count - 1; i >= 0; i--) {
            if (Resolve(objects, annotations.Items[i]) is PdfDictionary annotation &&
                selectedAnnotations.Contains(annotation)) {
                annotations.Items.RemoveAt(i);
            }
        }
    }

    private static HashSet<PdfDictionary> CollectSelectedAnnotations(
        Dictionary<int, PdfIndirectObject> objects,
        PdfSanitizationOptions policy) {
        var selected = new HashSet<PdfDictionary>();
        var visited = new HashSet<PdfObject>();
        foreach (PdfIndirectObject indirect in objects.Values) {
            CollectSelectedAnnotations(objects, indirect.Value, policy, selected, visited);
        }
        return selected;
    }

    private static void CollectSelectedAnnotations(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject value,
        PdfSanitizationOptions policy,
        HashSet<PdfDictionary> selected,
        HashSet<PdfObject> visited) {
        policy.CancellationToken.ThrowIfCancellationRequested();
        if (!visited.Add(value)) return;
        if (value is PdfStream stream) value = stream.Dictionary;
        if (value is PdfArray array) {
            for (int i = 0; i < array.Items.Count; i++) {
                if (array.Items[i] is not PdfReference) {
                    CollectSelectedAnnotations(objects, array.Items[i], policy, selected, visited);
                }
            }
            return;
        }
        if (value is not PdfDictionary dictionary) return;
        bool isTypedAnnotation = Resolve(objects, dictionary.Get<PdfObject>("Type")) is PdfName type &&
            string.Equals(type.Name, "Annot", StringComparison.Ordinal);
        if ((isTypedAnnotation && ShouldRemoveAnnotation(objects, dictionary, policy)) ||
            (!isTypedAnnotation && IsRichAnnotation(objects, dictionary, policy, out _))) {
            selected.Add(dictionary);
        }
        if (dictionary.Items.TryGetValue("Annots", out PdfObject? annotationsObject) &&
            Resolve(objects, annotationsObject) is PdfArray annotations) {
            for (int i = 0; i < annotations.Items.Count; i++) {
                if (Resolve(objects, annotations.Items[i]) is PdfDictionary annotation &&
                    ShouldRemoveAnnotation(objects, annotation, policy)) {
                    selected.Add(annotation);
                }
            }
        }
        foreach (PdfObject child in dictionary.Items.Values) {
            if (child is not PdfReference) CollectSelectedAnnotations(objects, child, policy, selected, visited);
        }
    }

    private static HashSet<PdfDictionary> CollectSelectedFileSpecifications(
        Dictionary<int, PdfIndirectObject> objects,
        PdfSanitizationOptions policy) {
        var selected = new HashSet<PdfDictionary>();
        if (!policy.ShouldRemoveEmbeddedFiles) return selected;
        var visited = new HashSet<PdfObject>();
        foreach (PdfIndirectObject indirect in objects.Values) {
            CollectSelectedFileSpecifications(objects, indirect.Value, policy, selected, visited);
        }
        return selected;
    }

    private static void CollectSelectedFileSpecifications(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject value,
        PdfSanitizationOptions policy,
        HashSet<PdfDictionary> selected,
        HashSet<PdfObject> visited) {
        policy.CancellationToken.ThrowIfCancellationRequested();
        if (!visited.Add(value)) return;
        if (value is PdfStream stream) value = stream.Dictionary;
        if (value is PdfArray array) {
            for (int index = 0; index < array.Items.Count; index++) {
                if (array.Items[index] is not PdfReference) {
                    CollectSelectedFileSpecifications(objects, array.Items[index], policy, selected, visited);
                }
            }
            return;
        }
        if (value is not PdfDictionary dictionary) return;
        if (dictionary.Items.ContainsKey("EF")) selected.Add(dictionary);
        foreach (PdfObject child in dictionary.Items.Values) {
            if (child is not PdfReference) {
                CollectSelectedFileSpecifications(objects, child, policy, selected, visited);
            }
        }
    }

    private static void NeutralizeSelectedPayloadObjects(
        Dictionary<int, PdfIndirectObject> objects,
        PdfSanitizationOptions policy) {
        if (!policy.ShouldRemoveEmbeddedFiles) return;
        foreach (KeyValuePair<int, PdfIndirectObject> item in objects.ToArray()) {
            if (item.Value.Value is not PdfStream stream ||
                Resolve(objects, stream.Dictionary.Get<PdfObject>("Type")) is not PdfName type ||
                !string.Equals(type.Name, "EmbeddedFile", StringComparison.Ordinal)) continue;
            objects[item.Key] = new PdfIndirectObject(
                item.Value.ObjectNumber,
                item.Value.Generation,
                new PdfStream(new PdfDictionary(), Array.Empty<byte>()));
        }
    }

    private static void RemoveEmptyContainers(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject value) {
        PdfDictionary? dictionary = value is PdfStream stream ? stream.Dictionary : value as PdfDictionary;
        if (dictionary is null) {
            return;
        }

        RemoveEmptyDictionary(objects, dictionary, "AA");
        RemoveEmptyDictionary(objects, dictionary, "Names");
        RemoveEmptyArray(objects, dictionary, "Annots");
        RemoveEmptyArray(objects, dictionary, "Next");
    }

    private static void RemoveEmptyDictionary(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary owner,
        string key) {
        if (owner.Items.TryGetValue(key, out PdfObject? value) &&
            Resolve(objects, value) is PdfDictionary dictionary &&
            dictionary.Items.Count == 0) {
            owner.Items.Remove(key);
        }
    }

    private static void RemoveEmptyArray(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary owner,
        string key) {
        if (owner.Items.TryGetValue(key, out PdfObject? value) &&
            Resolve(objects, value) is PdfArray array &&
            array.Items.Count == 0) {
            owner.Items.Remove(key);
        }
    }

    private static bool TryGetForbiddenAction(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary dictionary,
        PdfSanitizationOptions policy,
        out PdfSanitizationFindingKind kind,
        out PdfSanitizationActionKind actionKind,
        out string? detail) {
        kind = PdfSanitizationFindingKind.ActiveAction;
        actionKind = PdfSanitizationActionKind.None;
        detail = null;
        if (Resolve(objects, dictionary.Get<PdfObject>("S")) is not PdfName actionName) {
            return false;
        }

        string actionType = actionName.Name;
        actionKind = PdfSanitizationOptions.GetActionKind(actionType);
        if (actionType == "URI") {
            string? uri = dictionary.Items.TryGetValue("URI", out PdfObject? target) ? (Resolve(objects, target) as PdfStringObj)?.UriValue : null;
            bool hasUri = uri is not null;
            if (policy.ShouldRemoveAction(actionType, hasUri ? uri : null)) {
                kind = policy.ActionKindsToRemove.HasValue
                    ? PdfSanitizationFindingKind.ActiveAction
                    : PdfSanitizationFindingKind.UnsafeUri;
                detail = hasUri ? uri : actionType;
                return true;
            }

            return false;
        }

        if (!policy.ShouldRemoveAction(actionType)) {
            return false;
        }

        detail = actionType;
        return true;
    }

    private static bool IsRichAnnotation(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary dictionary,
        PdfSanitizationOptions policy,
        out string? subtype) {
        subtype = null;
        if (Resolve(objects, dictionary.Get<PdfObject>("Subtype")) is not PdfName name ||
            !policy.ShouldRemoveRichAnnotation(name.Name)) {
            return false;
        }

        subtype = name.Name;
        return RichAnnotationSubtypes.Contains(subtype);
    }

    private static bool TryGetString(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary dictionary,
        string key,
        out string? value) {
        if (dictionary.Items.TryGetValue(key, out PdfObject? item) && Resolve(objects, item) is PdfStringObj text) {
            value = text.Value;
            return true;
        }

        value = null;
        return false;
    }

    private static bool ContainsSelectedJavaScriptAction(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject value,
        PdfSanitizationOptions policy,
        PdfSanitizerNamedJavaScriptScan scan) {
        if (scan.TryGetCached(value, out bool cached)) return cached;

        var pending = new Stack<(PdfObject Value, int NameTreeDepth, bool CountReferenceAsNameTreeNode, bool ArrayItemsAreNameTreeNodes)>();
        var visitedObjects = new HashSet<PdfObject>();
        var visitedReferences = new HashSet<(int ObjectNumber, int Generation)>();
        pending.Push((value, 0, true, false));

        while (pending.Count > 0) {
            policy.CancellationToken.ThrowIfCancellationRequested();
            (PdfObject current, int nameTreeDepth, bool countReferenceAsNameTreeNode, bool arrayItemsAreNameTreeNodes) = pending.Pop();
            scan.EnsureDepth(nameTreeDepth);

            if (current is PdfReference reference) {
                var key = (reference.ObjectNumber, reference.Generation);
                if (!visitedReferences.Add(key)) continue;
                scan.ConsumeWorkNode();
                if (countReferenceAsNameTreeNode) scan.ConsumeNameTreeNode();
                if (!PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject? indirect)) continue;
                pending.Push((indirect.Value, nameTreeDepth, false, arrayItemsAreNameTreeNodes));
                continue;
            }

            if (!visitedObjects.Add(current)) continue;
            if (current is PdfStream stream) {
                pending.Push((stream.Dictionary, nameTreeDepth, false, false));
                continue;
            }
            if (current is PdfDictionary dictionary) {
                if (TryGetForbiddenAction(objects, dictionary, policy, out _, out PdfSanitizationActionKind actionKind, out _) &&
                    actionKind == PdfSanitizationActionKind.JavaScript) {
                    scan.Cache(value, true);
                    return true;
                }
                foreach (KeyValuePair<string, PdfObject> child in dictionary.Items) {
                    bool isKids = string.Equals(child.Key, "Kids", StringComparison.Ordinal);
                    pending.Push((child.Value, isKids ? nameTreeDepth + 1 : nameTreeDepth, false, isKids));
                }
                continue;
            }
            if (current is PdfArray array) {
                for (int i = 0; i < array.Items.Count; i++) {
                    pending.Push((array.Items[i], nameTreeDepth, arrayItemsAreNameTreeNodes, false));
                }
            }
        }
        scan.Cache(value, false);
        return false;
    }

    private sealed class PdfSanitizerNamedJavaScriptScan {
        private readonly int _maximumDepth;
        private readonly int _maximumNameTreeNodes;
        private readonly int _maximumWorkNodes;
        private readonly Dictionary<(int ObjectNumber, int Generation), bool> _referenceRootResults = new();
        private readonly Dictionary<PdfObject, bool> _directRootResults = new();
        private int _traversedNameTreeNodes;
        private int _traversedWorkNodes;

        internal PdfSanitizerNamedJavaScriptScan(int maximumDepth, int maximumNameTreeNodes, int maximumWorkNodes) {
            _maximumDepth = maximumDepth;
            _maximumNameTreeNodes = maximumNameTreeNodes;
            _maximumWorkNodes = maximumWorkNodes;
        }

        internal bool TryGetCached(PdfObject root, out bool result) {
            return root is PdfReference reference
                ? _referenceRootResults.TryGetValue((reference.ObjectNumber, reference.Generation), out result)
                : _directRootResults.TryGetValue(root, out result);
        }

        internal void Cache(PdfObject root, bool result) {
            if (root is PdfReference reference) {
                _referenceRootResults[(reference.ObjectNumber, reference.Generation)] = result;
            } else {
                _directRootResults[root] = result;
            }
        }

        internal void EnsureDepth(int depth) {
            if (depth > _maximumDepth) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxNameTreeDepth), _maximumDepth, depth);
            }
        }

        internal void ConsumeNameTreeNode() {
            _traversedNameTreeNodes++;
            if (_traversedNameTreeNodes > _maximumNameTreeNodes) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxNameTreeNodes), _maximumNameTreeNodes, _traversedNameTreeNodes);
            }
        }

        internal void ConsumeWorkNode() {
            _traversedWorkNodes++;
            if (_traversedWorkNodes > _maximumWorkNodes) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxIndirectObjects), _maximumWorkNodes, _traversedWorkNodes);
            }
        }
    }

    private static PdfObject? Resolve(Dictionary<int, PdfIndirectObject> objects, PdfObject? value) {
        return PdfObjectLookup.Resolve(objects, value);
    }
}
