namespace OfficeIMO.Pdf;

internal static partial class PdfMerger {
    private static byte[] ApplyFormPolicy(
        byte[] merged,
        IReadOnlyList<ImportedSource> sources,
        int primarySourceIndex,
        PdfMergeStructureMode mode,
        PdfMergeCollisionMode collisionMode,
        List<PdfMergeDecision> decisions,
        PdfLoadOptions readOptions, CancellationToken cancellationToken) {
        ValidateXfaFormPolicy(sources, primarySourceIndex, mode);
        int totalCount = sources.Sum(static source => source.FormFieldCount);
        int incomingCount = sources.Where((source, index) => index != primarySourceIndex).Sum(static source => source.FormFieldCount);
        bool needsXfaCleanup = sources.Any(static source => source.Document.AcroFormXfa is not null) &&
            (mode == PdfMergeStructureMode.KeepPrimary || mode == PdfMergeStructureMode.Drop);
        if (totalCount == 0 && !needsXfaCleanup) {
            decisions.Add(new PdfMergeDecision("Forms", mode, "No AcroForm fields were present."));
            return merged;
        }
        if (mode == PdfMergeStructureMode.RejectIncoming && incomingCount > 0) {
            throw Refusal("MergePolicy.Forms", new InvalidOperationException("PDF merge policy rejected " + incomingCount + " incoming AcroForm field(s)."));
        }
        if (mode == PdfMergeStructureMode.Combine) ValidateCombinableForms(sources);

        var renamed = new List<string>();
        int dropped = 0;
        IReadOnlyList<string> expectedNames;
        byte[] output = RewriteForms(merged, sources, primarySourceIndex, mode, collisionMode, renamed, ref dropped, out expectedNames, readOptions, cancellationToken);
        ValidateFormReadback(output, expectedNames, RefreshOwnedOutputReadOptions(readOptions, output), cancellationToken);
        string action;
        int imported = 0;
        switch (mode) {
            case PdfMergeStructureMode.KeepPrimary: action = "Rebuilt the primary AcroForm and removed incoming widgets."; dropped = incomingCount; break;
            case PdfMergeStructureMode.RejectIncoming: action = "Rebuilt the primary AcroForm; no incoming fields were present."; break;
            case PdfMergeStructureMode.Drop: action = "Removed the AcroForm and all widget annotations."; break;
            case PdfMergeStructureMode.Combine: action = "Combined AcroForm field roots, widgets, values, and appearances."; imported = incomingCount - dropped; break;
            default: throw new ArgumentOutOfRangeException(nameof(mode));
        }
        decisions.Add(new PdfMergeDecision("Forms", mode, action, imported, dropped, renamed.AsReadOnly()));
        return output;
    }

    private static void ValidateXfaFormPolicy(IReadOnlyList<ImportedSource> sources, int primarySourceIndex, PdfMergeStructureMode mode) {
        bool primaryHasXfa = sources[primarySourceIndex].Document.AcroFormXfa is not null;
        int incomingXfaCount = sources.Where((source, index) => index != primarySourceIndex && source.Document.AcroFormXfa is not null).Count();
        if (mode == PdfMergeStructureMode.Drop) return;
        if (mode == PdfMergeStructureMode.RejectIncoming && incomingXfaCount > 0) {
            throw Refusal("MergePolicy.Xfa", new InvalidOperationException("PDF merge policy rejected " + incomingXfaCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " incoming XFA form(s)."));
        }
        if (mode == PdfMergeStructureMode.Combine && (primaryHasXfa || incomingXfaCount > 0)) {
            throw Refusal("MergePolicy.Xfa", new NotSupportedException("Combining XFA forms is not supported; flatten or remove XFA before merging."));
        }
        if (primaryHasXfa) {
            throw Refusal("MergePolicy.Xfa", new NotSupportedException("The primary XFA form cannot be preserved by this merge policy. Flatten or remove XFA before merging, or explicitly drop forms."));
        }
    }

    private static void ValidateXfaSourceBeforePreparation(
        PdfReadDocument source,
        int sourceIndex,
        int primarySourceIndex,
        PdfMergeStructureMode mode) {
        if (source.AcroFormXfa is null || mode == PdfMergeStructureMode.Drop) return;
        if (mode == PdfMergeStructureMode.Combine) {
            throw Refusal("MergePolicy.Xfa", new NotSupportedException("Combining XFA forms is not supported; flatten or remove XFA before merging."));
        }
        if (sourceIndex == primarySourceIndex) {
            throw Refusal("MergePolicy.Xfa", new NotSupportedException("The primary XFA form cannot be preserved by this merge policy. Flatten or remove XFA before merging, or explicitly drop forms."));
        }
        if (mode == PdfMergeStructureMode.RejectIncoming) {
            throw Refusal("MergePolicy.Xfa", new InvalidOperationException("PDF merge policy rejected an incoming XFA form."));
        }
    }

    private static void ValidateCombinableForms(IReadOnlyList<ImportedSource> sources) {
        for (int sourceIndex = 0; sourceIndex < sources.Count; sourceIndex++) {
            PdfReadDocument document = sources[sourceIndex].Document;
            if (document.AcroFormXfa != null) throw Refusal("MergePolicy.Xfa", new NotSupportedException("Combining XFA forms is not supported; flatten or remove XFA before merging."));
            if (document.FormFields.Any(static field => field.Kind == PdfFormFieldKind.Signature)) {
                throw Refusal("MergePolicy.SignatureFields", new NotSupportedException("Combining signature fields is not supported because a full-rewrite merge cannot preserve their signature validity."));
            }
        }
    }

    private static int[] CollectAcroFormFieldRoots(
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadDocument document,
        PdfPageExtractor.ObjectCollector collector) {
        if (!document.Security.RootObjectNumber.HasValue ||
            !objects.TryGetValue(document.Security.RootObjectNumber.Value, out PdfIndirectObject? catalogObject) ||
            catalogObject.Value is not PdfDictionary catalog ||
            !catalog.Items.TryGetValue("AcroForm", out PdfObject? acroFormObject) ||
            ResolveDictionary(objects, acroFormObject) is not PdfDictionary acroForm ||
            !acroForm.Items.TryGetValue("Fields", out PdfObject? fieldsObject) ||
            ResolveObject(objects, fieldsObject) is not PdfArray fields) {
            return Array.Empty<int>();
        }

        if (fields.Items.Any(item => item is not PdfReference))
            throw Refusal("MergePolicy.FieldHierarchy", new NotSupportedException("Form composition requires indirect AcroForm field roots."));
        collector.CollectObjectGraph(acroFormObject);
        return fields.Items
            .OfType<PdfReference>()
            .Select(static reference => reference.ObjectNumber)
            .Distinct()
            .ToArray();
    }

    private static int[] PrepareSelectedAcroFormFieldRoots(
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadDocument document,
        IReadOnlyCollection<int> selectedPageObjectNumbers,
        out int fieldCount) {
        AlignFormParents(objects, document);
        var pageNumberByObjectNumber = document.Pages
            .Select((page, index) => new { page.ObjectNumber, PageNumber = index + 1 })
            .ToDictionary(static item => item.ObjectNumber, static item => item.PageNumber);
        var selectedPageNumbers = new HashSet<int>();
        foreach (int pageObjectNumber in selectedPageObjectNumbers) {
            if (!pageNumberByObjectNumber.TryGetValue(pageObjectNumber, out int pageNumber)) {
                throw new InvalidOperationException("Selected PDF form page was not found in the source page tree.");
            }
            selectedPageNumbers.Add(pageNumber);
        }
        var selectedWidgetObjectNumbers = new HashSet<int>();
        foreach (int pageObjectNumber in selectedPageObjectNumbers) {
            if (!objects.TryGetValue(pageObjectNumber, out PdfIndirectObject? pageObject) ||
                pageObject.Value is not PdfDictionary pageDictionary ||
                !pageDictionary.Items.TryGetValue("Annots", out PdfObject? annotationsObject) ||
                ResolveObject(objects, annotationsObject) is not PdfArray annotations) {
                continue;
            }
            foreach (PdfReference annotationReference in annotations.Items.OfType<PdfReference>()) {
                if (ResolveDictionary(objects, annotationReference)?.Get<PdfName>("Subtype")?.Name == "Widget") {
                    selectedWidgetObjectNumbers.Add(annotationReference.ObjectNumber);
                }
            }
        }

        var roots = new List<int>();
        foreach (PdfFormField field in document.FormFields) {
            PdfFormWidget[] selectedWidgets = field.Widgets
                .Where(widget =>
                    (widget.PageNumber.HasValue && selectedPageNumbers.Contains(widget.PageNumber.Value)) ||
                    (widget.ObjectNumber.HasValue && selectedWidgetObjectNumbers.Contains(widget.ObjectNumber.Value)))
                .ToArray();
            if (field.Widgets.Count > 0 && selectedWidgets.Length == 0) continue;
            if (!field.ObjectNumber.HasValue ||
                !objects.TryGetValue(field.ObjectNumber.Value, out PdfIndirectObject? fieldObject) ||
                fieldObject.Value is not PdfDictionary fieldDictionary) {
                throw Refusal("MergePolicy.FieldHierarchy", new NotSupportedException("Partial-page form composition requires indirect AcroForm field dictionaries."));
            }
            if (selectedWidgets.Any(static widget => !widget.ObjectNumber.HasValue)) {
                throw Refusal("MergePolicy.FieldHierarchy", new NotSupportedException("Partial-page form composition requires indirect widget annotations."));
            }

            var clone = new PdfDictionary();
            foreach (KeyValuePair<string, PdfObject> entry in fieldDictionary.Items) clone.Items[entry.Key] = entry.Value;
            MaterializeInheritedFormAttributes(objects, clone);
            if (field.Widgets.Count > 0 && clone.Get<PdfName>("Subtype")?.Name != "Widget") {
                var selectedKids = new PdfArray();
                foreach (PdfFormWidget widget in selectedWidgets) {
                    int widgetObjectNumber = widget.ObjectNumber!.Value;
                    if (!objects.TryGetValue(widgetObjectNumber, out PdfIndirectObject? widgetObject)) {
                        throw new InvalidOperationException("Selected PDF form widget was not found in the source object graph.");
                    }
                    selectedKids.Items.Add(new PdfReference(widgetObjectNumber, widgetObject.Generation));
                }
                clone.Items["Kids"] = selectedKids;
            }

            objects[fieldObject.ObjectNumber] = new PdfIndirectObject(fieldObject.ObjectNumber, fieldObject.Generation, clone);
            roots.Add(fieldObject.ObjectNumber);
        }

        fieldCount = roots.Count;
        return RetainFormHierarchy(objects, roots).Items.OfType<PdfReference>().Select(reference => reference.ObjectNumber).ToArray();
    }

    private static void CollectAcroFormResources(
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadDocument document,
        PdfPageExtractor.ObjectCollector collector) {
        if (!document.Security.RootObjectNumber.HasValue ||
            !objects.TryGetValue(document.Security.RootObjectNumber.Value, out PdfIndirectObject? catalogObject) ||
            catalogObject.Value is not PdfDictionary catalog ||
            !catalog.Items.TryGetValue("AcroForm", out PdfObject? acroFormObject) ||
            ResolveDictionary(objects, acroFormObject) is not PdfDictionary acroForm) {
            return;
        }
        if (acroForm.Items.TryGetValue("DR", out PdfObject? defaultResources)) {
            collector.CollectObjectGraph(defaultResources);
        }
    }

    private static byte[] RewriteForms(
        byte[] merged,
        IReadOnlyList<ImportedSource> sources,
        int primarySourceIndex,
        PdfMergeStructureMode mode,
        PdfMergeCollisionMode collisionMode,
        List<string> renamed,
        ref int dropped,
        out IReadOnlyList<string> expectedNames,
        PdfLoadOptions readOptions, CancellationToken cancellationToken) {
        PdfReadDocument document = PdfReadDocument.OpenOwned(merged, readOptions, cancellationToken);
        var names = new List<string>();
        int localDropped = dropped;
        byte[] output = PdfDocumentObjectGraphRewriter.Rewrite(merged, document, readOptions, null, (objects, security) => {
            var formSources = sources.Select(source => new FormCompositionSource(source.Document, source.Objects, source.FormFieldRootObjectNumbers, source.OutputNumberMap!)).ToArray();
            ComposeFormGraph(objects, RequireCatalog(objects, security), document, formSources, primarySourceIndex, mode, collisionMode, renamed, names, ref localDropped, cancellationToken);
            return security.InfoObjectNumber.HasValue && objects.ContainsKey(security.InfoObjectNumber.Value) ? security.InfoObjectNumber : null;
        }, forkSource: true, cancellationToken: cancellationToken);
        dropped = localDropped;
        expectedNames = names.OrderBy(static name => name, StringComparer.Ordinal).ToArray();
        return output;
    }

    /// <summary>Combines mapped field graphs for both document merging and catalog-preserving page import.</summary>
    private static void ComposeFormGraph(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog,
        PdfReadDocument document, IReadOnlyList<FormCompositionSource> sources, int primarySourceIndex,
        PdfMergeStructureMode mode, PdfMergeCollisionMode collisionMode, List<string> renamed,
        List<string> names, ref int localDropped, CancellationToken cancellationToken) {
        List<MergedFormRoot> roots = FindFormRoots(objects, sources);
        bool IncludeSource(int index) => mode == PdfMergeStructureMode.Combine ||
            ((mode == PdfMergeStructureMode.KeepPrimary || mode == PdfMergeStructureMode.RejectIncoming) && index == primarySourceIndex);
        MergedFormRoot[] retainedRoots = roots.Where(root => IncludeSource(root.SourceIndex)).ToArray();
        foreach (MergedFormRoot root in retainedRoots) MaterializeInheritedFormAttributes(objects, root.FieldDictionary);
        var namespaces = retainedRoots.GroupBy(root => (root.SourceIndex, Namespace: FindFormNamespace(objects, root.RootObjectNumber)))
            .OrderBy(group => group.Key.SourceIndex == primarySourceIndex ? 0 : 1).ThenBy(group => group.Key.SourceIndex).ToArray();
        var reservedNames = new HashSet<string>(roots.Select(root => root.FieldName), StringComparer.Ordinal);
        foreach (var group in namespaces) reservedNames.Add(group.Key.Namespace.Name);
        var selected = new List<MergedFormRoot>();
        var occupiedNamespaces = new HashSet<string>(StringComparer.Ordinal);
        var fieldNames = new HashSet<string>(StringComparer.Ordinal);
        var droppedWidgetObjectNumbers = new HashSet<int>(roots.Where(root => !IncludeSource(root.SourceIndex))
            .SelectMany(root => root.WidgetObjectNumbers));

        foreach (var group in namespaces) {
            cancellationToken.ThrowIfCancellationRequested();
            int sourceIndex = group.Key.SourceIndex;
            bool include = true;
            string originalNamespace = group.Key.Namespace.Name;
            string fieldNamespace = originalNamespace;
            if (include && !occupiedNamespaces.Add(fieldNamespace)) {
                if (collisionMode == PdfMergeCollisionMode.Reject) throw Refusal("MergePolicy.FieldNameCollision", new InvalidOperationException("PDF AcroForm field name collision: " + fieldNamespace));
                if (collisionMode == PdfMergeCollisionMode.KeepFirst) {
                    include = false;
                    localDropped += group.Count();
                } else {
                    if (roots.Any(candidate => candidate.SourceIndex == sourceIndex &&
                        (candidate.FieldDictionary.Items.ContainsKey("AA") || candidate.FieldDictionary.Items.ContainsKey("A") ||
                        candidate.WidgetObjectNumbers.Any(widget => objects[widget].Value is PdfDictionary dictionary &&
                            (dictionary.Items.ContainsKey("AA") || dictionary.Items.ContainsKey("A"))))))
                        throw Refusal("MergePolicy.FieldActions", new NotSupportedException("Renaming colliding AcroForm fields with actions requires retargeting field-name references; this combination is not supported."));
                    fieldNamespace = GetUniqueFormFieldName(fieldNamespace, sourceIndex, reservedNames);
                    reservedNames.Add(fieldNamespace);
                    occupiedNamespaces.Add(fieldNamespace);
                    var namespaceDictionary = (PdfDictionary)objects[group.Key.Namespace.ObjectNumber].Value;
                    namespaceDictionary.Items["T"] = new PdfStringObj(fieldNamespace, true);
                }
            }
            foreach (MergedFormRoot root in group) {
                if (!include) { foreach (int widget in root.WidgetObjectNumbers) droppedWidgetObjectNumbers.Add(widget); continue; }
                if (fieldNamespace != originalNamespace) {
                    string renamedField = root.FieldName.Insert(originalNamespace.Length, fieldNamespace.Substring(originalNamespace.Length));
                    renamed.Add("source " + sourceIndex + ": " + root.FieldName + " -> " + renamedField);
                    root.FieldName = renamedField;
                }
                if (!fieldNames.Add(root.FieldName)) throw Refusal("MergePolicy.FieldNameCollision", new InvalidOperationException("PDF AcroForm field name collision: " + root.FieldName));
                PrepareFormRoot(objects, root);
                selected.Add(root);
                names.Add(root.FieldName);
            }
        }

        RemoveDroppedWidgets(objects, document, droppedWidgetObjectNumbers);
        catalog.Items.Remove("AcroForm");
        if (selected.Count > 0) catalog.Items["AcroForm"] = BuildMergedAcroForm(objects, selected, sources, primarySourceIndex, cancellationToken);
    }

    private static List<MergedFormRoot> FindFormRoots(
        Dictionary<int, PdfIndirectObject> objects,
        IReadOnlyList<FormCompositionSource> sources) {
        var byRoot = new Dictionary<int, MergedFormRoot>();
        var visited = new HashSet<int>();
        for (int sourceIndex = 0; sourceIndex < sources.Count; sourceIndex++) {
            FormCompositionSource source = sources[sourceIndex];
            IReadOnlyDictionary<int, int> numberMap = source.NumberMap ??
                throw new InvalidOperationException("PDF merge form mapping was not initialized.");
            PdfObject? defaultResources = CloneMappedAcroFormDefaultResources(source, numberMap, objects);
            for (int rootIndex = 0; rootIndex < source.FormFieldRootObjectNumbers.Length; rootIndex++) {
                if (numberMap.TryGetValue(source.FormFieldRootObjectNumbers[rootIndex], out int mappedRoot)) {
                    CollectFormTerminals(
                        objects,
                        sourceIndex,
                        mappedRoot,
                        string.Empty,
                        source.Document.AcroFormDefaultAppearance,
                        source.Document.AcroFormQuadding,
                        defaultResources,
                        byRoot,
                        visited);
                }
            }
        }

        return byRoot.Values.OrderBy(static root => root.SourceIndex).ThenBy(static root => root.RootObjectNumber).ToList();
    }

    private static void CollectFormTerminals(
        Dictionary<int, PdfIndirectObject> objects,
        int sourceIndex,
        int fieldObjectNumber,
        string parentName,
        string? sourceDefaultAppearance,
        int? sourceQuadding,
        PdfObject? sourceDefaultResources,
        Dictionary<int, MergedFormRoot> byRoot,
        HashSet<int> visited) {
        if (!visited.Add(fieldObjectNumber) ||
            !objects.TryGetValue(fieldObjectNumber, out PdfIndirectObject? indirect) ||
            indirect.Value is not PdfDictionary field) {
            return;
        }

        string partialName = field.Items.TryGetValue("T", out PdfObject? nameObject) && ResolveObject(objects, nameObject) is PdfStringObj name
            ? name.Value
            : string.Empty;
        string fullName = string.IsNullOrEmpty(parentName)
            ? partialName
            : string.IsNullOrEmpty(partialName) ? parentName : parentName + "." + partialName;
        var fieldChildren = new List<PdfReference>();
        var widgets = new List<int>();
        string? fieldType = (ResolveObject(objects, field.Items.TryGetValue("FT", out PdfObject? fieldTypeObject) ? fieldTypeObject : null) as PdfName)?.Name;
        if (field.Items.TryGetValue("Kids", out PdfObject? kidsObject) && ResolveObject(objects, kidsObject) is PdfArray kids) {
            foreach (PdfObject kidObject in kids.Items) {
                if (kidObject is not PdfReference kidReference || ResolveDictionary(objects, kidReference) is not PdfDictionary kid) continue;
                // A nameless widget kid is a widget of this field. Some producers repeat the parent's /FT on
                // each widget; only a different type would make the kid a separately typed field.
                bool pureWidget = kid.Get<PdfName>("Subtype")?.Name == "Widget" &&
                    !kid.Items.ContainsKey("T") &&
                    (!kid.Items.TryGetValue("FT", out PdfObject? kidTypeObject) ||
                        fieldType is not null && (ResolveObject(objects, kidTypeObject) as PdfName)?.Name == fieldType) &&
                    !kid.Items.ContainsKey("Kids");
                if (pureWidget) widgets.Add(kidReference.ObjectNumber); else fieldChildren.Add(kidReference);
            }
        }

        if (fieldChildren.Count > 0) {
            for (int childIndex = 0; childIndex < fieldChildren.Count; childIndex++) {
                AlignFormParent(objects, fieldChildren[childIndex].ObjectNumber, fieldObjectNumber);
                CollectFormTerminals(
                    objects,
                    sourceIndex,
                    fieldChildren[childIndex].ObjectNumber,
                    fullName,
                    sourceDefaultAppearance,
                    sourceQuadding,
                    sourceDefaultResources,
                    byRoot,
                    visited);
            }

            return;
        }

        if (field.Get<PdfName>("Subtype")?.Name == "Widget") widgets.Add(fieldObjectNumber);
        if (string.IsNullOrEmpty(fullName)) throw Refusal("MergePolicy.UnnamedFields", new NotSupportedException("Combining unnamed AcroForm fields is not supported."));
        var discovered = new MergedFormRoot(
            sourceIndex,
            fieldObjectNumber,
            fullName,
            field,
            widgets,
            sourceDefaultAppearance,
            sourceQuadding,
            sourceDefaultResources);
        if (!byRoot.TryGetValue(fieldObjectNumber, out MergedFormRoot? existing)) {
            byRoot[fieldObjectNumber] = discovered;
            return;
        }

        foreach (int widgetObjectNumber in widgets) {
            if (!existing.WidgetObjectNumbers.Contains(widgetObjectNumber)) existing.WidgetObjectNumbers.Add(widgetObjectNumber);
        }
    }

    private static string GetUniqueFormFieldName(string fieldName, int sourceIndex, HashSet<string> names) {
        int sequence = 1;
        while (true) {
            string candidate = fieldName + "_source" + (sourceIndex + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) +
                (sequence == 1 ? string.Empty : "_" + sequence.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (!names.Contains(candidate)) return candidate;
            sequence++;
        }
    }

    private static void PrepareFormRoot(Dictionary<int, PdfIndirectObject> objects, MergedFormRoot root) {
        MaterializeInheritedFormAttributes(objects, root.FieldDictionary);
        if (!root.FieldDictionary.Items.ContainsKey("DA") && !string.IsNullOrEmpty(root.SourceDefaultAppearance)) {
            root.FieldDictionary.Items["DA"] = new PdfStringObj(root.SourceDefaultAppearance!, true);
        }
        if (!root.FieldDictionary.Items.ContainsKey("Q") && root.SourceQuadding.HasValue) {
            root.FieldDictionary.Items["Q"] = new PdfNumber(root.SourceQuadding.Value);
        }
        if (!root.FieldDictionary.Items.ContainsKey("DR") && root.SourceDefaultResources != null) {
            root.FieldDictionary.Items["DR"] = root.SourceDefaultResources;
        }
    }

    private static PdfObject? CloneMappedAcroFormDefaultResources(FormCompositionSource source, IReadOnlyDictionary<int, int> numberMap, Dictionary<int, PdfIndirectObject> objects) {
        if (!source.Document.Security.RootObjectNumber.HasValue ||
            !source.Objects.TryGetValue(source.Document.Security.RootObjectNumber.Value, out PdfIndirectObject? catalogObject) ||
            catalogObject.Value is not PdfDictionary catalog ||
            !catalog.Items.TryGetValue("AcroForm", out PdfObject? acroFormObject) ||
            ResolveDictionary(source.Objects, acroFormObject) is not PdfDictionary acroForm ||
            !acroForm.Items.TryGetValue("DR", out PdfObject? defaultResources)) {
            return null;
        }

        return CloneMappedFormObject(defaultResources, numberMap, objects);
    }

    private static PdfObject CloneMappedFormObject(PdfObject value, IReadOnlyDictionary<int, int> numberMap, Dictionary<int, PdfIndirectObject> objects) {
        if (value is PdfReference reference) {
            if (!numberMap.TryGetValue(reference.ObjectNumber, out int mapped)) {
                throw new InvalidOperationException("PDF merge form resource mapping was incomplete.");
            }
            return new PdfReference(mapped, objects[mapped].Generation);
        }
        if (value is PdfArray array) {
            var clone = new PdfArray();
            foreach (PdfObject item in array.Items) clone.Items.Add(CloneMappedFormObject(item, numberMap, objects));
            return clone;
        }
        if (value is PdfDictionary dictionary) {
            var clone = new PdfDictionary();
            foreach (KeyValuePair<string, PdfObject> item in dictionary.Items) clone.Items[item.Key] = CloneMappedFormObject(item.Value, numberMap, objects);
            return clone;
        }
        if (value is PdfStream stream) {
            return new PdfStream((PdfDictionary)CloneMappedFormObject(stream.Dictionary, numberMap, objects), (byte[])stream.Data.Clone(), stream.DecodingFailed, stream.DecodingError);
        }
        if (value is PdfStringObj text) return new PdfStringObj(text.RawBytes, text.UseTextStringEncoding);
        if (value is PdfName name) return new PdfName(name.Name);
        if (value is PdfNumber number) return new PdfNumber(number.Value);
        if (value is PdfBoolean boolean) return new PdfBoolean(boolean.Value);
        return PdfNull.Instance;
    }

    private static void MaterializeInheritedFormAttributes(Dictionary<int, PdfIndirectObject> objects, PdfDictionary field) {
        string[] inheritedKeys = { "FT", "Ff", "V", "DV", "DA", "Q", "Opt", "MaxLen", "AA" };
        PdfDictionary current = field;
        var visited = new HashSet<int>();
        while (current.Items.TryGetValue("Parent", out PdfObject? parentObject) &&
            parentObject is PdfReference parentReference &&
            visited.Add(parentReference.ObjectNumber) &&
            ResolveDictionary(objects, parentReference) is PdfDictionary parent) {
            for (int keyIndex = 0; keyIndex < inheritedKeys.Length; keyIndex++) {
                string key = inheritedKeys[keyIndex];
                if (!field.Items.ContainsKey(key) && parent.Items.TryGetValue(key, out PdfObject? value)) field.Items[key] = value;
            }

            current = parent;
        }
    }

    private static void RemoveDroppedWidgets(Dictionary<int, PdfIndirectObject> objects, PdfReadDocument document, HashSet<int> droppedWidgets) {
        if (droppedWidgets.Count == 0) return;
        foreach (PdfReadPage page in document.Pages) {
            if (!objects.TryGetValue(page.ObjectNumber, out PdfIndirectObject? pageObject) || pageObject.Value is not PdfDictionary pageDictionary ||
                !pageDictionary.Items.TryGetValue("Annots", out PdfObject? annotationsObject) || ResolveObject(objects, annotationsObject) is not PdfArray annotations) continue;
            var kept = new PdfArray();
            foreach (PdfObject annotation in annotations.Items) {
                if (annotation is PdfReference reference && droppedWidgets.Contains(reference.ObjectNumber)) continue;
                kept.Items.Add(annotation);
            }
            if (kept.Items.Count == 0) pageDictionary.Items.Remove("Annots"); else pageDictionary.Items["Annots"] = kept;
        }
    }

    private static void ValidateFormReadback(byte[] output, IReadOnlyList<string> expectedNames, PdfLoadOptions readOptions, CancellationToken cancellationToken) {
        string[] actual = PdfReadDocument.OpenOwned(output, readOptions, cancellationToken).FormFields.Select(static field => field.Name ?? string.Empty).OrderBy(static name => name, StringComparer.Ordinal).ToArray();
        if (!actual.SequenceEqual(expectedNames, StringComparer.Ordinal)) throw new InvalidOperationException("PDF AcroForm merge validation failed; the artifact was not returned.");
    }

    private sealed class MergedFormRoot {
        internal MergedFormRoot(int sourceIndex, int rootObjectNumber, string fieldName, PdfDictionary fieldDictionary, List<int> widgetObjectNumbers, string? sourceDefaultAppearance, int? sourceQuadding, PdfObject? sourceDefaultResources) { SourceIndex = sourceIndex; RootObjectNumber = rootObjectNumber; FieldName = fieldName; FieldDictionary = fieldDictionary; WidgetObjectNumbers = widgetObjectNumbers; SourceDefaultAppearance = sourceDefaultAppearance; SourceQuadding = sourceQuadding; SourceDefaultResources = sourceDefaultResources; }
        internal int SourceIndex { get; } internal int RootObjectNumber { get; } internal string FieldName { get; set; }
        internal PdfDictionary FieldDictionary { get; } internal List<int> WidgetObjectNumbers { get; }
        internal string? SourceDefaultAppearance { get; } internal int? SourceQuadding { get; } internal PdfObject? SourceDefaultResources { get; }
    }
}
