using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfPageExtractor {
    internal static CatalogRewriteState ExtractCatalogRewriteState(Dictionary<int, PdfIndirectObject> sourceObjects,
        string trailerRaw, PdfReadDocument document, CancellationToken cancellationToken = default) {
        CatalogRewriteState state = ExtractCatalogRewriteState(sourceObjects, trailerRaw, cancellationToken);
        state.SourceEncryption = PdfSourceEncryptionContext.Create(sourceObjects, trailerRaw,
            document.Security, document.ReadOptions, cancellationToken);
        state.SourceFileForm = PdfRewriteFileForm.Read(document);
        return state;
    }

    internal static CatalogRewriteState ExtractCatalogRewriteState(Dictionary<int, PdfIndirectObject> sourceObjects,
        string? trailerRaw = null, CancellationToken cancellationToken = default) =>
        ExtractCatalogRewriteState(sourceObjects, trailerRaw, cancellationToken, cancellationToken);

    /// <summary>
    /// Builds catalog rewrite state whose deferred page and destination indexes observe
    /// <paramref name="deferredCancellationToken"/> instead of the token used for the eager catalog read.
    /// </summary>
    internal static CatalogRewriteState ExtractCatalogRewriteState(Dictionary<int, PdfIndirectObject> sourceObjects,
        string? trailerRaw, CancellationToken cancellationToken, CancellationToken deferredCancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDictionary? dictionary = PdfSyntax.FindCatalog(sourceObjects, trailerRaw, cancellationToken);
        if (dictionary is not null) {
            string? pageMode = dictionary.Get<PdfName>("PageMode")?.Name;
            string? pageLayout = dictionary.Get<PdfName>("PageLayout")?.Name;
            dictionary.Items.TryGetValue("Version", out var catalogVersion);
            dictionary.Items.TryGetValue("Lang", out var catalogLanguage);
            dictionary.Items.TryGetValue("PageLabels", out var pageLabels);
            dictionary.Items.TryGetValue("Dests", out var namedDestinations);
            dictionary.Items.TryGetValue("OpenAction", out var openAction);
            dictionary.Items.TryGetValue("Outlines", out var outlines);
            dictionary.Items.TryGetValue("ViewerPreferences", out var viewerPreferences);
            dictionary.Items.TryGetValue("Metadata", out var xmpMetadata);
            dictionary.Items.TryGetValue("URI", out var catalogUri);
            dictionary.Items.TryGetValue("OutputIntents", out var outputIntents);
            dictionary.Items.TryGetValue("Names", out var names);
            dictionary.Items.TryGetValue("AF", out var associatedFiles);
            dictionary.Items.TryGetValue("OCProperties", out var optionalContent);
            return new CatalogRewriteState(pageMode, pageLayout, BuildCatalogVersion(sourceObjects, catalogVersion), BuildCatalogLanguage(sourceObjects, catalogLanguage), BuildOutlines(sourceObjects, outlines, dictionary.Items.ContainsKey("StructTreeRoot"), cancellationToken), pageLabels, namedDestinations, BuildNamedDestinationNameTree(sourceObjects, names, cancellationToken), openAction, BuildViewerPreferences(sourceObjects, viewerPreferences, cancellationToken), BuildXmpMetadata(sourceObjects, xmpMetadata), BuildCatalogUri(sourceObjects, catalogUri, cancellationToken), BuildOutputIntents(sourceObjects, outputIntents, cancellationToken), BuildEmbeddedFiles(sourceObjects, names, cancellationToken), BuildAssociatedFiles(sourceObjects, associatedFiles, cancellationToken), BuildOptionalContent(sourceObjects, optionalContent, cancellationToken), GetPageObjectNumbersInDocumentOrder(sourceObjects, dictionary, cancellationToken), sourceObjects, deferredCancellationToken);
        }
    
        return new CatalogRewriteState(null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null);
    }
    
    internal static CatalogRewriteState PruneCatalogStateForPages(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        CatalogRewriteState catalogState,
        HashSet<int> copiedPageObjectIds,
        IReadOnlyList<int>? orderedPageObjectNumbers = null,
        int outputPageIndexOffset = 0,
        IReadOnlyDictionary<int, int>? outputPageIndexByPageObjectNumber = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var namedDestinations = BuildNamedDestinationsForPages(sourceObjects, catalogState.NamedDestinations, copiedPageObjectIds, catalogState.GetDirectNamedDestinationPageIndexForRepeatedUse(), cancellationToken);
        var namedDestinationNameTree = BuildNamedDestinationNameTreeForPages(sourceObjects, catalogState.NamedDestinationNameTree, copiedPageObjectIds, catalogState.GetNamedDestinationPageIndexForRepeatedUse(), cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        var openAction = BuildOpenActionForPages(sourceObjects, catalogState.OpenAction, copiedPageObjectIds, cancellationToken);
        HashSet<string>? removedNames = null;
        if (catalogState.Outlines is not null && catalogState.SourcePageObjectNumbers?.Count > copiedPageObjectIds.Count) {
            removedNames = GetNamedDestinationNames(sourceObjects, catalogState.NamedDestinations, catalogState.NamedDestinationNameTree, cancellationToken);
            removedNames.ExceptWith(GetNamedDestinationNames(sourceObjects, namedDestinations, namedDestinationNameTree, cancellationToken));
        }
        var outlines = BuildOutlinesForPages(sourceObjects, catalogState.Outlines, copiedPageObjectIds, removedNames, cancellationToken);
        var pageLabels = BuildPageLabelsForPages(sourceObjects, catalogState.PageLabels, orderedPageObjectNumbers, outputPageIndexOffset, outputPageIndexByPageObjectNumber, catalogState.SourcePageIndexes, catalogState.PageLabelEntries, cancellationToken);
        string? pageMode = outlines is null && string.Equals(catalogState.PageMode, "UseOutlines", StringComparison.Ordinal)
            ? null
            : catalogState.PageMode;
        return new CatalogRewriteState(pageMode, catalogState.PageLayout, catalogState.CatalogVersion, catalogState.CatalogLanguage, outlines, pageLabels, namedDestinations, namedDestinationNameTree, openAction, catalogState.ViewerPreferences, catalogState.XmpMetadata, catalogState.CatalogUri, catalogState.OutputIntents, catalogState.EmbeddedFiles, catalogState.AssociatedFiles, catalogState.OptionalContent) {
            SourceEncryption = catalogState.SourceEncryption,
            SourceFileForm = catalogState.SourceFileForm
        };
    }
    
    /// <summary>Reports the catalog navigation that subset pruning removed because it targets pages outside the output.</summary>
    private static void ReportPrunedCatalogNavigation(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        CatalogRewriteState source,
        CatalogRewriteState pruned,
        ICollection<string> report,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        int removedNames = CountDirectNames(source.NamedDestinations) - CountDirectNames(pruned.NamedDestinations) +
            CountTreeNames(source.NamedDestinationNameTree) - CountTreeNames(pruned.NamedDestinationNameTree);
        if (removedNames > 0) report.Add(PdfPageNavigationReport.NamedDestinationsRemoved(removedNames));
        if (source.OpenAction is not null && pruned.OpenAction is null) report.Add(PdfPageNavigationReport.OpenActionRemoved);

        int CountDirectNames(PdfObject? value) => ResolveDictionary(sourceObjects, value)?.Items.Count ?? 0;
        int CountTreeNames(PdfObject? value) =>
            ResolveDictionary(sourceObjects, value) is PdfDictionary tree && ResolveObject(sourceObjects, tree.Items.TryGetValue("Names", out var names) ? names : null) is PdfArray array
                ? array.Items.Count / 2
                : 0;
    }

    /// <summary>Removes link annotations whose destinations are outside the copied pages.</summary>
    internal static Dictionary<int, Dictionary<string, PdfObject>>? BuildPageOverridesWithFilteredDestinationLinks(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        IReadOnlyList<int> pageObjectNumbers,
        Dictionary<int, Dictionary<string, PdfObject>>? pageOverrides,
        CatalogRewriteState catalogState,
        HashSet<int> copiedPageObjectIds,
        CancellationToken cancellationToken = default) =>
        BuildPageOverridesWithFilteredDestinationLinks(sourceObjects, pageObjectNumbers, pageOverrides, catalogState,
            copiedPageObjectIds, removedDestinationNames: null, report: null, cancellationToken);

    /// <summary>
    /// Removes link annotations whose destinations are outside the copied pages and adds the number removed to
    /// <paramref name="report"/>. When <paramref name="removedDestinationNames"/> is supplied, a named link is removed
    /// only when its <see cref="DestinationNameKey"/> is in that set; other names are kept as found.
    /// </summary>
    internal static Dictionary<int, Dictionary<string, PdfObject>>? BuildPageOverridesWithFilteredDestinationLinks(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        IReadOnlyList<int> pageObjectNumbers,
        Dictionary<int, Dictionary<string, PdfObject>>? pageOverrides,
        CatalogRewriteState catalogState,
        HashSet<int> copiedPageObjectIds,
        ISet<string>? removedDestinationNames,
        ICollection<string>? report,
        CancellationToken cancellationToken) {
        HashSet<string>? availableDestinationNames = removedDestinationNames is null
            ? GetNamedDestinationNames(sourceObjects, catalogState.NamedDestinations, catalogState.NamedDestinationNameTree, cancellationToken)
            : null;
        Func<string, bool, bool> isNameAvailable = availableDestinationNames is not null
            ? (name, _) => availableDestinationNames.Contains(name)
            : (name, isNameObject) => !removedDestinationNames!.Contains(DestinationNameKey(name, isNameObject));
        int removedLinks = 0;
        Dictionary<int, Dictionary<string, PdfObject>>? result = null;
    
        if (pageOverrides is not null && pageOverrides.Count > 0) {
            result = new Dictionary<int, Dictionary<string, PdfObject>>();
            foreach (var pageEntry in pageOverrides) {
                cancellationToken.ThrowIfCancellationRequested();
                result[pageEntry.Key] = new Dictionary<string, PdfObject>(pageEntry.Value);
            }
        }
    
        var visitedPages = new HashSet<int>();
        foreach (int pageObjectNumber in pageObjectNumbers) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!visitedPages.Add(pageObjectNumber) ||
                !sourceObjects.TryGetValue(pageObjectNumber, out var pageObject) ||
                pageObject.Value is not PdfDictionary pageDictionary) {
                continue;
            }
    
            Dictionary<string, PdfObject>? existingOverrides = null;
            if (result is not null) {
                result.TryGetValue(pageObjectNumber, out existingOverrides);
            }
            PdfObject? annotationsObject = existingOverrides is not null && existingOverrides.TryGetValue("Annots", out var overrideAnnotations)
                ? overrideAnnotations
                : pageDictionary.Items.TryGetValue("Annots", out var pageAnnotations) ? pageAnnotations : null;
    
            if (!TryFilterLinkAnnotations(sourceObjects, annotationsObject, isNameAvailable, copiedPageObjectIds, out var filteredAnnotations, ref removedLinks, cancellationToken)) {
                continue;
            }
    
            result ??= new Dictionary<int, Dictionary<string, PdfObject>>();
            if (!result.TryGetValue(pageObjectNumber, out var overrides)) {
                overrides = new Dictionary<string, PdfObject>();
                result[pageObjectNumber] = overrides;
            }
    
            overrides["Annots"] = filteredAnnotations;
        }

        if (report is not null && removedLinks > 0) report.Add(PdfPageNavigationReport.LinksRemoved(removedLinks));
        return result ?? pageOverrides;
    }
    
    private static HashSet<string> GetNamedDestinationNames(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        PdfObject? namedDestinations,
        PdfObject? namedDestinationNameTree,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var names = new HashSet<string>(StringComparer.Ordinal);
    
        if (ResolveDictionary(sourceObjects, namedDestinations) is PdfDictionary directDestinations) {
            foreach (var name in directDestinations.Items.Keys) {
                cancellationToken.ThrowIfCancellationRequested();
                names.Add(name);
            }
        }
    
        if (ResolveDictionary(sourceObjects, namedDestinationNameTree) is PdfDictionary nameTree &&
            nameTree.Items.TryGetValue("Names", out var namesObject) &&
            ResolveObject(sourceObjects, namesObject) is PdfArray nameArray) {
            for (int i = 0; i + 1 < nameArray.Items.Count; i += 2) {
                cancellationToken.ThrowIfCancellationRequested();
                if (TryGetNamedDestinationName(sourceObjects, nameArray.Items[i], out string? destinationName)) {
                    names.Add(destinationName!);
                }
            }
        }
    
        return names;
    }
    
    private static bool TryFilterLinkAnnotations(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        PdfObject? annotationsObject,
        Func<string, bool, bool> isNameAvailable,
        HashSet<int> copiedPageObjectIds,
        out PdfArray filteredAnnotations,
        ref int removedLinks,
        CancellationToken cancellationToken = default) {
        filteredAnnotations = new PdfArray();
        if (ResolveObject(sourceObjects, annotationsObject) is not PdfArray annotations) {
            return false;
        }
    
        bool removed = false;
        foreach (var annotation in annotations.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (TryGetNamedDestinationLinkName(sourceObjects, annotation, out string? destinationName, out bool isNameObject) &&
                !isNameAvailable(destinationName!, isNameObject)) {
                removed = true;
                removedLinks++;
                continue;
            }

            if (TryGetDirectDestinationLink(sourceObjects, annotation, out PdfObject? destination) &&
                !IsDestinationForCopiedPages(destination!, copiedPageObjectIds, cancellationToken)) {
                removed = true;
                removedLinks++;
                continue;
            }
    
            filteredAnnotations.Items.Add(annotation);
        }
    
        return removed;
    }
    
    private static bool TryGetNamedDestinationLinkName(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        PdfObject annotationObject,
        out string? destinationName,
        out bool isNameObject) {
        destinationName = null;
        isNameObject = false;
        if (ResolveDictionary(sourceObjects, annotationObject) is not PdfDictionary annotation ||
            annotation.Get<PdfName>("Subtype")?.Name != "Link") {
            return false;
        }

        if (annotation.Items.TryGetValue("Dest", out var directDestination) &&
            TryGetNamedDestinationName(sourceObjects, directDestination, out destinationName)) {
            isNameObject = ResolveObject(sourceObjects, directDestination) is PdfName;
            return true;
        }
    
        if (!annotation.Items.TryGetValue("A", out var actionObject) ||
            ResolveDictionary(sourceObjects, actionObject) is not PdfDictionary action ||
            action.Get<PdfName>("S")?.Name != "GoTo" ||
            !action.Items.TryGetValue("D", out var actionDestination)) {
            return false;
        }
    
        isNameObject = ResolveObject(sourceObjects, actionDestination) is PdfName;
        return TryGetNamedDestinationName(sourceObjects, actionDestination, out destinationName);
    }

    /// <summary>
    /// Keys a destination name by its token type: a name object refers to the catalog /Dests dictionary and a string
    /// to the /Names /Dests tree, so the same text in both namespaces is two different destinations.
    /// </summary>
    internal static string DestinationNameKey(string name, bool isNameObject) => (isNameObject ? "/" : "(") + name;

    private static bool TryGetDirectDestinationLink(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        PdfObject annotationObject,
        out PdfObject? destination) {
        destination = null;
        if (ResolveDictionary(sourceObjects, annotationObject) is not PdfDictionary annotation ||
            annotation.Get<PdfName>("Subtype")?.Name != "Link") {
            return false;
        }

        if (annotation.Items.TryGetValue("Dest", out var directDestination) &&
            TryResolveDirectDestination(sourceObjects, directDestination, out destination)) {
            return true;
        }

        if (!annotation.Items.TryGetValue("A", out var actionObject) ||
            ResolveDictionary(sourceObjects, actionObject) is not PdfDictionary action ||
            action.Get<PdfName>("S")?.Name != "GoTo" ||
            !action.Items.TryGetValue("D", out var actionDestination) ||
            !TryResolveDirectDestination(sourceObjects, actionDestination, out destination)) {
            return false;
        }

        return true;
    }

    private static bool TryResolveDirectDestination(Dictionary<int, PdfIndirectObject> sourceObjects, PdfObject? destinationObject, out PdfObject? destination) {
        destination = ResolveObject(sourceObjects, destinationObject);
        if (destination is PdfDictionary dictionary &&
            dictionary.Items.TryGetValue("D", out var explicitDestination)) {
            destination = ResolveObject(sourceObjects, explicitDestination);
        }

        if (destination is PdfArray array &&
            array.Items.Count > 0 &&
            array.Items[0] is PdfReference) {
            return true;
        }

        destination = null;
        return false;
    }
    
    private static bool TryGetNamedDestinationName(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        PdfObject? destinationObject,
        out string? destinationName) {
        destinationName = null;
        PdfObject? destination = ResolveObject(sourceObjects, destinationObject);
        if (destination is PdfStringObj text) {
            destinationName = text.Value;
            return true;
        }
    
        if (destination is PdfName name) {
            destinationName = name.Name;
            return true;
        }
    
        return false;
    }
}
