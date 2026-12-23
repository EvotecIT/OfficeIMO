using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfPageExtractor {
    internal static byte[] ExtractPages(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        PdfDocumentProperties metadata,
        int[] pageObjectNumbers,
        Dictionary<int, Dictionary<string, PdfObject>>? pageOverrides = null,
        IEnumerable<AdditionalObject>? additionalObjects = null,
        CatalogRewriteState? catalogState = null,
        PdfFileVersion fileVersion = PdfFileVersion.Pdf14,
        long? maximumOutputBytes = null,
        Action<IReadOnlyDictionary<int, int>>? captureObjectNumbers = null,
        ICollection<string>? report = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (maximumOutputBytes <= 0L) throw new ArgumentOutOfRangeException(nameof(maximumOutputBytes));
        catalogState ??= CatalogRewriteState.Empty;
        var copiedPageObjectIds = new HashSet<int>();
        foreach (int pageObjectNumber in pageObjectNumbers) {
            cancellationToken.ThrowIfCancellationRequested();
            copiedPageObjectIds.Add(pageObjectNumber);
        }
        CatalogRewriteState sourceCatalogState = catalogState;
        catalogState = PruneCatalogStateForPages(sourceObjects, catalogState, copiedPageObjectIds, pageObjectNumbers,
            cancellationToken: cancellationToken);
        if (report is not null) ReportPrunedCatalogNavigation(sourceObjects, sourceCatalogState, catalogState, report, cancellationToken);
        pageOverrides = BuildPageOverridesWithFilteredDestinationLinks(sourceObjects, pageObjectNumbers, pageOverrides,
            catalogState, copiedPageObjectIds, removedDestinationNames: null, report, cancellationToken);
    
        var collector = new ObjectCollector(sourceObjects, pageOverrides, cancellationToken: cancellationToken);
        foreach (int pageObjectNumber in pageObjectNumbers) {
            collector.CollectPage(pageObjectNumber);
        }
    
        collector.CollectObjectGraph(catalogState.Outlines);
        collector.CollectObjectGraph(catalogState.PageLabels);
        collector.CollectObjectGraph(catalogState.NamedDestinationNameTree);
        collector.CollectObjectGraph(catalogState.OpenAction);
        collector.CollectObjectGraph(catalogState.XmpMetadata);
        collector.CollectObjectGraph(catalogState.CatalogUri);
        collector.CollectObjectGraph(catalogState.OutputIntents);
        collector.CollectObjectGraph(catalogState.EmbeddedFiles);
        collector.CollectObjectGraph(catalogState.AssociatedFiles);
        collector.CollectObjectGraph(catalogState.OptionalContent);
        var extraObjects = additionalObjects?.ToArray() ?? Array.Empty<AdditionalObject>();
        foreach (var extraObject in extraObjects) {
            collector.CollectObjectGraph(extraObject.Value);
        }

        var sourceIds = collector.ObjectIds;
        int numberMapCapacity = GetBoundedExtractionCollectionCount(sourceIds.Count, extraObjects.Length);
        var numberMap = new Dictionary<int, int>(numberMapCapacity);
        for (int i = 0; i < sourceIds.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            numberMap[sourceIds[i]] = i + 1;
        }
    
        int nextObjectId = sourceIds.Count + 1;
        foreach (var extraObject in extraObjects) {
            if (numberMap.ContainsKey(extraObject.PseudoObjectNumber)) {
                throw new InvalidOperationException("Additional PDF object id collides with a copied source object.");
            }
    
            numberMap[extraObject.PseudoObjectNumber] = nextObjectId++;
        }
    
        var clonedPages = new List<ClonedPageObject>();
        var seenPages = PdfCollectionSizing.CreateHashSet<int>(pageObjectNumbers.Length, pageObjectNumbers.Length);
        var outputPageObjectIds = new int[pageObjectNumbers.Length];
        for (int i = 0; i < pageObjectNumbers.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            int pageObjectNumber = pageObjectNumbers[i];
            if (seenPages.Add(pageObjectNumber)) {
                outputPageObjectIds[i] = numberMap[pageObjectNumber];
                continue;
            }
    
            int clonedPageObjectId = nextObjectId++;
            outputPageObjectIds[i] = clonedPageObjectId;
            Dictionary<string, PdfObject>? sourcePageOverrides = pageOverrides is not null && pageOverrides.TryGetValue(pageObjectNumber, out var overrides)
                ? overrides
                : null;
            var clonedAnnotationState = BuildClonedAnnotationState(sourceObjects, pageObjectNumber, sourcePageOverrides, ref nextObjectId, cancellationToken);
            clonedPages.Add(new ClonedPageObject(pageObjectNumber, clonedPageObjectId, clonedAnnotationState.PageOverrides, clonedAnnotationState.AnnotationObjectMap));
        }
    
        int pagesId = nextObjectId++;
        int catalogId = nextObjectId++;
        int infoId = nextObjectId;
        var context = new SerializationContext(numberMap, pagesId, collector.MaterializedPageValues, sourceObjects, pageOverrides,
            cancellationToken: cancellationToken);
        int serializedObjectCapacity = GetSerializedObjectCapacity(sourceIds.Count, extraObjects.Length, clonedPages, cancellationToken);
        var objects = new List<PdfSerializedObject>(serializedObjectCapacity);
        long serializedObjectBytes = 0L;
        PdfFileForm form = PdfRewriteFileForm.Limit(catalogState.SourceFileForm, fileVersion);
        // Object streams make the file smaller than its objects, so only the written bytes can be held to the limit.
        bool enforceOutputLimit = maximumOutputBytes.HasValue && form != PdfFileForm.ObjectStreams;
        long objectBytesLimit = enforceOutputLimit ? maximumOutputBytes!.Value : long.MaxValue;
    
        foreach (int sourceId in sourceIds) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!sourceObjects.TryGetValue(sourceId, out var sourceObject)) {
                throw new InvalidOperationException("PDF object " + sourceId.ToString(CultureInfo.InvariantCulture) + " was referenced but not found.");
            }
    
            int newId = numberMap[sourceId];
            if (enforceOutputLimit) {
                PdfObject sizeCheckValue = sourceObject.Value is PdfDictionary pageDictionary && collector.PageObjectIds.Contains(sourceId)
                    ? BuildPageDictionaryForSizeCheck(pageDictionary, sourceId, context)
                    : sourceObject.Value;
                EnsureSerializedIndirectObjectWithinLimit(
                    sizeCheckValue,
                    context,
                    newId,
                    objectBytesLimit - serializedObjectBytes - (ReferenceEquals(sizeCheckValue, sourceObject.Value) ? 0L : 64L));
            }
            PdfSerializedObject serializedObject = sourceObject.Value is PdfDictionary dictionary && collector.PageObjectIds.Contains(sourceId)
                ? SerializeIndirectPageDictionary(newId, dictionary, sourceId, context)
                : SerializeIndirectObjectForAssembly(newId, sourceObject.Value, context);

            AddBoundedObject(objects, serializedObject, objectBytesLimit, ref serializedObjectBytes);
        }
    
        foreach (var extraObject in extraObjects) {
            cancellationToken.ThrowIfCancellationRequested();
            int newId = numberMap[extraObject.PseudoObjectNumber];
            if (enforceOutputLimit) {
                EnsureSerializedIndirectObjectWithinLimit(
                    extraObject.Value,
                    context,
                    newId,
                    objectBytesLimit - serializedObjectBytes);
            }
            PdfSerializedObject serializedObject = SerializeIndirectObjectForAssembly(newId, extraObject.Value, context);
            AddBoundedObject(objects, serializedObject, objectBytesLimit, ref serializedObjectBytes);
        }
    
        foreach (var clonedPage in clonedPages) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!sourceObjects.TryGetValue(clonedPage.SourcePageObjectNumber, out var sourceObject) ||
                sourceObject.Value is not PdfDictionary dictionary) {
                throw new InvalidOperationException("PDF page object " + clonedPage.SourcePageObjectNumber.ToString(CultureInfo.InvariantCulture) + " was referenced but not found.");
            }
    
            var clonedNumberMap = new Dictionary<int, int>(numberMap.Count);
            foreach (KeyValuePair<int, int> entry in numberMap) {
                cancellationToken.ThrowIfCancellationRequested();
                clonedNumberMap.Add(entry.Key, entry.Value);
            }
            clonedNumberMap[clonedPage.SourcePageObjectNumber] = clonedPage.OutputPageObjectNumber;
            foreach (var annotation in clonedPage.AnnotationObjectMap) {
                cancellationToken.ThrowIfCancellationRequested();
                clonedNumberMap[annotation.Key] = annotation.Value;
            }
    
            var clonedPageOverrides = clonedPage.PageOverrides is null
                ? null
                : new Dictionary<int, Dictionary<string, PdfObject>> {
                    [clonedPage.SourcePageObjectNumber] = clonedPage.PageOverrides
            };
            var clonedContext = new SerializationContext(clonedNumberMap, pagesId, collector.MaterializedPageValues, sourceObjects, clonedPageOverrides,
                cancellationToken: cancellationToken);
            if (enforceOutputLimit) {
                PdfDictionary clonedSizeCheckDictionary = BuildPageDictionaryForSizeCheck(dictionary, clonedPage.SourcePageObjectNumber, clonedContext);
                EnsureSerializedIndirectObjectWithinLimit(
                    clonedSizeCheckDictionary,
                    clonedContext,
                    clonedPage.OutputPageObjectNumber,
                    objectBytesLimit - serializedObjectBytes - 64L);
            }
            PdfSerializedObject serializedPage = SerializeIndirectPageDictionary(
                clonedPage.OutputPageObjectNumber, dictionary, clonedPage.SourcePageObjectNumber, clonedContext);
            AddBoundedObject(objects, serializedPage, objectBytesLimit, ref serializedObjectBytes);
    
            foreach (var annotation in clonedPage.AnnotationObjectMap) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!sourceObjects.TryGetValue(annotation.Key, out var annotationObject)) {
                    throw new InvalidOperationException("PDF annotation object " + annotation.Key.ToString(CultureInfo.InvariantCulture) + " was referenced but not found.");
                }
    
                if (enforceOutputLimit) {
                    EnsureSerializedIndirectObjectWithinLimit(
                        annotationObject.Value,
                        clonedContext,
                        annotation.Value,
                        objectBytesLimit - serializedObjectBytes);
                }
                PdfSerializedObject serializedAnnotation = SerializeIndirectObjectForAssembly(annotation.Value, annotationObject.Value, clonedContext);
                AddBoundedObject(objects, serializedAnnotation, objectBytesLimit, ref serializedObjectBytes);
            }
        }
    
        AddBoundedObject(objects, PdfSerializedObject.FromBytes(PdfObjectBytes.WrapIndirectObjectCancellable(
            pagesId, PdfPageTreeBuilder.BuildPagesDictionaryBytes(outputPageObjectIds, cancellationToken), cancellationToken)), objectBytesLimit, ref serializedObjectBytes);
        AddBoundedObject(objects, PdfSerializedObject.FromBytes(PdfObjectBytes.WrapIndirectObjectCancellable(
            catalogId, BuildCatalogDictionaryBytes(pagesId, catalogState, context), cancellationToken)), objectBytesLimit, ref serializedObjectBytes);
        AddBoundedObject(objects, PdfSerializedObject.FromBytes(PdfObjectBytes.WrapIndirectObjectCancellable(
            infoId, BuildInfoDictionaryBytesCancellable(metadata, cancellationToken), cancellationToken)),
            objectBytesLimit, ref serializedObjectBytes);
    
        byte[] result = maximumOutputBytes.HasValue
            ? AssembleBounded(objects, catalogId, infoId, fileVersion, form, maximumOutputBytes.Value, cancellationToken)
            : Assemble(objects, catalogId, infoId, fileVersion, form, cancellationToken);
        if (catalogState.SourceEncryption is { } encryption) {
            result = encryption.ProtectGenerated(result, maximumOutputBytes, cancellationToken);
        }
        cancellationToken.ThrowIfCancellationRequested();
        captureObjectNumbers?.Invoke(numberMap);
        return result;
    }

    private static int GetSerializedObjectCapacity(
        int sourceObjectCount,
        int additionalObjectCount,
        IReadOnlyList<ClonedPageObject> clonedPages,
        CancellationToken cancellationToken) {
        long total = (long)sourceObjectCount + additionalObjectCount + clonedPages.Count + 3L;
        for (int index = 0; index < clonedPages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            total += clonedPages[index].AnnotationObjectMap.Count;
        }
        return GetBoundedExtractionCollectionCount(total);
    }

    private static int GetBoundedExtractionCollectionCount(int first, int second) =>
        GetBoundedExtractionCollectionCount((long)first + second);

    private static int GetBoundedExtractionCollectionCount(long total) {
        if (total > int.MaxValue) {
            throw new InvalidDataException("The extracted PDF exceeds the supported in-memory collection limits.");
        }
        return (int)total;
    }

    private static void AddBoundedObject(
        List<PdfSerializedObject> objects,
        PdfSerializedObject indirectObject,
        long maximumObjectBytes,
        ref long serializedObjectBytes) {
        if (serializedObjectBytes > maximumObjectBytes - indirectObject.Length) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The extracted PDF exceeds the configured output limit.");
        }
        serializedObjectBytes += indirectObject.Length;
        objects.Add(indirectObject);
    }

    private static byte[] AssembleBounded(
        IReadOnlyList<PdfSerializedObject> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfFileForm form,
        long maximumOutputBytes,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (form == PdfFileForm.ClassicTable) {
            // Only a classic file has a known length before it is written.
            long assembledLength = PdfFileAssembler.GetAssembledLength(objects, catalogId, infoId, fileVersion,
                cancellationToken: cancellationToken);
            if (assembledLength > maximumOutputBytes) {
                throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The extracted PDF exceeds the configured output limit.");
            }
            if (assembledLength > int.MaxValue) {
                throw new InvalidDataException("The extracted PDF exceeds the supported in-memory result size.");
            }
        }
        using FileStream output = PdfTemporaryFile.Create(".extract", FileOptions.RandomAccess, out _);
        using var boundedOutput = new PdfBoundedWriteStream(
            output,
            Math.Min(maximumOutputBytes, int.MaxValue),
            "The extracted PDF exceeds the configured output limit.");
        PdfFileAssembler.Assemble(
            boundedOutput,
            objects,
            catalogId,
            infoId,
            fileVersion,
            form: form,
            cancellationToken: cancellationToken);
        boundedOutput.Flush();
        if (output.Length > int.MaxValue) {
            throw new InvalidDataException("The extracted PDF exceeds the supported in-memory result size.");
        }
        var bytes = new byte[(int)output.Length];
        output.Position = 0L;
        int read = 0;
        while (read < bytes.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = output.Read(bytes, read, bytes.Length - read);
            if (count == 0) throw new EndOfStreamException("The temporary extracted PDF ended unexpectedly.");
            read += count;
        }
        return bytes;
    }

    
    private static ClonedAnnotationState BuildClonedAnnotationState(
        Dictionary<int, PdfIndirectObject> sourceObjects,
        int pageObjectNumber,
        Dictionary<string, PdfObject>? pageOverrides,
        ref int nextObjectId,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfObject? annotationsObject = pageOverrides is not null && pageOverrides.TryGetValue("Annots", out var overrideAnnotations)
            ? overrideAnnotations
            : null;
        if (!sourceObjects.TryGetValue(pageObjectNumber, out var pageObject) ||
            pageObject.Value is not PdfDictionary pageDictionary) {
            return ClonedAnnotationState.Empty;
        }

        if (annotationsObject is null &&
            !pageDictionary.Items.TryGetValue("Annots", out annotationsObject)) {
            return ClonedAnnotationState.Empty;
        }

        if (ResolveObject(sourceObjects, annotationsObject) is not PdfArray annotations) {
            return ClonedAnnotationState.Empty;
        }
    
        var annotationObjectMap = new Dictionary<int, int>();
        var clonedAnnotations = new PdfArray();
        bool hasClonedIndirectAnnotation = false;
    
        foreach (var annotation in annotations.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (annotation is PdfReference annotationReference &&
                PdfObjectLookup.TryGet(sourceObjects, annotationReference, out _)) {
                if (!annotationObjectMap.TryGetValue(annotationReference.ObjectNumber, out int clonedAnnotationObjectNumber)) {
                    clonedAnnotationObjectNumber = nextObjectId++;
                    annotationObjectMap[annotationReference.ObjectNumber] = clonedAnnotationObjectNumber;
                }
    
                clonedAnnotations.Items.Add(new PdfReference(annotationReference.ObjectNumber, annotationReference.Generation));
                hasClonedIndirectAnnotation = true;
                continue;
            }
    
            clonedAnnotations.Items.Add(annotation);
        }
    
        if (!hasClonedIndirectAnnotation && pageOverrides is null) {
            return ClonedAnnotationState.Empty;
        }

        var clonedPageOverrides = new Dictionary<string, PdfObject>(StringComparer.Ordinal);
        if (pageOverrides is not null) {
            foreach (KeyValuePair<string, PdfObject> entry in pageOverrides) {
                cancellationToken.ThrowIfCancellationRequested();
                clonedPageOverrides.Add(entry.Key, entry.Value);
            }
        }
        clonedPageOverrides["Annots"] = clonedAnnotations;

        return new ClonedAnnotationState(
            clonedPageOverrides,
            annotationObjectMap);
    }
    
    private static void ValidatePageNumbers(int[] pageNumbers, int pageCount, string paramName, CancellationToken cancellationToken) {
        for (int i = 0; i < pageNumbers.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            int pageNumber = pageNumbers[i];
            if (pageNumber < 1 || pageNumber > pageCount) {
                throw new ArgumentOutOfRangeException(paramName, "Page number " + pageNumber.ToString(CultureInfo.InvariantCulture) + " is outside the document page range 1-" + pageCount.ToString(CultureInfo.InvariantCulture) + ".");
            }
        }
    }
    
    private static void ValidatePageRanges(PdfPageRange[] ranges, int pageCount, string paramName, CancellationToken cancellationToken = default) {
        for (int i = 0; i < ranges.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            var range = ranges[i];
            if (range.FirstPage < 1) {
                throw new ArgumentOutOfRangeException(paramName, "Page range first page must be 1 or greater.");
            }
    
            if (range.LastPage < range.FirstPage) {
                throw new ArgumentOutOfRangeException(paramName, "Page range last page must be greater than or equal to first page.");
            }
    
            if (range.LastPage > pageCount) {
                throw new ArgumentOutOfRangeException(paramName, "Page range " + range.ToString() + " is outside the document page range 1-" + pageCount.ToString(CultureInfo.InvariantCulture) + ".");
            }
        }
    }
}
