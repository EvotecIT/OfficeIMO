using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>Serializes the active catalog-rooted object graph into a normalized full-rewrite PDF.</summary>
internal static class PdfDocumentObjectGraphRewriter {
    internal static byte[] Rewrite(
        byte[] sourcePdf,
        PdfLoadOptions? sourceReadOptions,
        PdfStandardEncryptionOptions? outputEncryption,
        Func<Dictionary<int, PdfIndirectObject>, PdfDocumentSecurityInfo, int?>? mutateObjectGraph = null,
        long? maximumOutputBytes = null,
        bool preserveSourceEncryption = true,
        Action<IReadOnlyDictionary<int, int>>? captureObjectNumbers = null,
        Func<PdfGeneratedOutputGrowth>? getGeneratedOutputGrowth = null,
        Action<PdfFileVersion>? captureFileVersion = null,
        CancellationToken cancellationToken = default) => RewriteCore(
            sourcePdf,
            sourceDocument: null,
            sourceReadOptions,
            outputEncryption,
            mutateObjectGraph,
            maximumOutputBytes,
            preserveSourceEncryption, captureObjectNumbers, getGeneratedOutputGrowth, fileVersionOverride: null, forkSource: false, forks: null, captureFileVersion, cancellationToken);

    /// <summary>
    /// Rewrites the parsed <paramref name="sourceDocument"/>. The edit changes its objects unless
    /// <paramref name="forkSource"/> is set, which gives the edit its own copy of whatever it reads and keeps the
    /// document reusable for further outputs. <paramref name="forks"/> are such copies that the caller already has.
    /// </summary>
    internal static byte[] Rewrite(
        byte[] sourcePdf,
        PdfReadDocument sourceDocument,
        PdfLoadOptions? sourceReadOptions,
        PdfStandardEncryptionOptions? outputEncryption,
        Func<Dictionary<int, PdfIndirectObject>, PdfDocumentSecurityInfo, int?>? mutateObjectGraph = null,
        long? maximumOutputBytes = null,
        bool preserveSourceEncryption = true,
        Action<IReadOnlyDictionary<int, int>>? captureObjectNumbers = null,
        Func<PdfGeneratedOutputGrowth>? getGeneratedOutputGrowth = null,
        PdfFileVersion? fileVersionOverride = null,
        bool forkSource = false,
        Dictionary<int, PdfIndirectObject>? forks = null,
        Action<PdfFileVersion>? captureFileVersion = null,
        CancellationToken cancellationToken = default) => RewriteCore(
            sourcePdf,
            sourceDocument,
            sourceReadOptions,
            outputEncryption,
            mutateObjectGraph,
            maximumOutputBytes,
            preserveSourceEncryption, captureObjectNumbers, getGeneratedOutputGrowth, fileVersionOverride, forkSource, forks, captureFileVersion, cancellationToken);

    private static byte[] RewriteCore(
        byte[] sourcePdf,
        PdfReadDocument? sourceDocument,
        PdfLoadOptions? sourceReadOptions,
        PdfStandardEncryptionOptions? outputEncryption,
        Func<Dictionary<int, PdfIndirectObject>, PdfDocumentSecurityInfo, int?>? mutateObjectGraph,
        long? maximumOutputBytes,
        bool preserveSourceEncryption, Action<IReadOnlyDictionary<int, int>>? captureObjectNumbers,
        Func<PdfGeneratedOutputGrowth>? getGeneratedOutputGrowth, PdfFileVersion? fileVersionOverride, bool forkSource,
        Dictionary<int, PdfIndirectObject>? forks, Action<PdfFileVersion>? captureFileVersion, CancellationToken cancellationToken) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        cancellationToken.ThrowIfCancellationRequested();
        if (maximumOutputBytes <= 0L) throw new ArgumentOutOfRangeException(nameof(maximumOutputBytes));

        PdfDocumentSecurityInfo security;
        Dictionary<int, PdfIndirectObject> objects;
        string trailerRaw;
        if (sourceDocument is null) {
            security = PdfSyntax.ReadDocumentSecurityInfo(
                sourcePdf,
                sourceReadOptions,
                includeParsedDetails: false,
                cancellationToken);
            var parsed = PdfSyntax.ParseObjects(sourcePdf, sourceReadOptions, out PdfRepairReport repairReport, out _, cancellationToken);
            objects = parsed.Map;
            trailerRaw = parsed.TrailerRaw;
            security = PdfSyntax.ReadDocumentSecurityInfo(
                sourcePdf,
                objects,
                trailerRaw,
                security,
                repairReport,
                sourceReadOptions,
                cancellationToken);
        } else {
            objects = forks ?? (forkSource ? ForkObjects(sourceDocument.Objects) : sourceDocument.Objects);
            trailerRaw = sourceDocument.TrailerRaw;
            security = sourceDocument.Security;
        }
        cancellationToken.ThrowIfCancellationRequested();
        // Read before the caller's edit, which can drop the metadata that names the standard.
        PdfFileForm sourceForm = !security.HasXrefStreams && !security.HasObjectStreams
            ? PdfFileForm.ClassicTable
            : PdfRewriteFileForm.Read(sourceDocument ?? PdfReadDocument.OpenBorrowed(sourcePdf, sourceReadOptions, cancellationToken));
        PdfSourceEncryptionContext? sourceEncryption = preserveSourceEncryption && outputEncryption is null
            ? PdfSourceEncryptionContext.Create(objects, trailerRaw, security, sourceReadOptions, cancellationToken)
            : null;
        byte[]? permanentFileId = outputEncryption == null
            ? PdfSyntax.ReadPermanentTrailerIdentifier(trailerRaw)
            : null;
        int rootObjectNumber = RequireRootObjectNumber(security, objects);
        int? infoObjectNumber = mutateObjectGraph is null
            ? FindInfoObjectNumber(security, objects)
            : mutateObjectGraph(objects, security);
        // A trailer Info entry that names an undefined object carries no metadata.
        if (infoObjectNumber.HasValue && !objects.ContainsKey(infoObjectNumber.Value)) infoObjectNumber = null;
        cancellationToken.ThrowIfCancellationRequested();
        rootObjectNumber = RequireRootObjectNumber(security, objects);

        var collector = new PdfPageExtractor.ObjectCollector(objects, cancellationToken: cancellationToken, undefinedReferencesAreNull: true);
        PdfIndirectObject root = objects[rootObjectNumber];
        collector.CollectObjectGraph(new PdfReference(root.ObjectNumber, root.Generation));
        if (infoObjectNumber.HasValue) {
            PdfIndirectObject info = objects[infoObjectNumber.Value];
            collector.CollectObjectGraph(new PdfReference(info.ObjectNumber, info.Generation));
        }

        IReadOnlyList<int> reachableObjectNumbers = collector.ObjectIds;
        PdfFileVersion fileVersion = PdfFileAssembler.ParseHeaderVersionOrDefault(PdfSyntax.GetHeaderVersion(sourcePdf));
        bool requiresPdf20 = reachableObjectNumbers.Any(objectNumber =>
            objects[objectNumber].ReadOnlyValue is PdfDictionary dictionary &&
            string.Equals(dictionary.Get<PdfName>("Type")?.Name, "Page", StringComparison.Ordinal) &&
            string.Equals(dictionary.Get<PdfName>("Tabs")?.Name, "A", StringComparison.Ordinal));
        bool requiresPdf16 = reachableObjectNumbers.Any(objectNumber =>
                objects[objectNumber].ReadOnlyValue is PdfStream stream &&
                stream.Dictionary.Get<PdfName>("Subtype")?.Name == "OpenType");
        bool requiresPdf15 = reachableObjectNumbers.Any(objectNumber =>
            objects[objectNumber].ReadOnlyValue is PdfDictionary dictionary &&
            dictionary.Get<PdfNumber>("Ff") is PdfNumber flags &&
            ((int)flags.Value & (16777216 | 33554432 | 67108864)) != 0) ||
            reachableObjectNumbers.Any(objectNumber =>
                objects[objectNumber].ReadOnlyValue is PdfDictionary dictionary &&
                string.Equals(dictionary.Get<PdfName>("Type")?.Name, "Page", StringComparison.Ordinal) &&
                dictionary.Get<PdfName>("Tabs") is not null);
        PdfFileVersion minimumVersion = requiresPdf20 ? PdfFileVersion.Pdf20 : requiresPdf16 ? PdfFileVersion.Pdf16 : requiresPdf15 ? PdfFileVersion.Pdf15 : PdfFileVersion.Pdf14;
        if (fileVersionOverride.HasValue) {
            // The caller owns the version contract, for example a PDF/A part that fixes the PDF version.
            fileVersion = fileVersionOverride.Value;
        } else if (fileVersion < minimumVersion && !CatalogDeclaresAtLeast(root.Value as PdfDictionary, objects, minimumVersion)) {
            fileVersion = PdfFileAssembler.RequireAtLeast(fileVersion, minimumVersion);
            if (root.Value is PdfDictionary catalog && catalog.Items.ContainsKey("Version")) {
                catalog.Items["Version"] = new PdfName(PdfFileAssembler.GetHeaderVersion(minimumVersion));
                collector = new PdfPageExtractor.ObjectCollector(objects, cancellationToken: cancellationToken, undefinedReferencesAreNull: true);
                collector.CollectObjectGraph(new PdfReference(root.ObjectNumber, root.Generation));
                if (infoObjectNumber.HasValue) {
                    PdfIndirectObject info = objects[infoObjectNumber.Value];
                    collector.CollectObjectGraph(new PdfReference(info.ObjectNumber, info.Generation));
                }
                reachableObjectNumbers = collector.ObjectIds;
            }
        }
        captureFileVersion?.Invoke(fileVersion);
        PdfFileForm form = PdfRewriteFileForm.Limit(sourceForm, fileVersion);
        var numberMap = new Dictionary<int, int>(reachableObjectNumbers.Count);
        for (int i = 0; i < reachableObjectNumbers.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            numberMap[reachableObjectNumbers[i]] = i + 1;
        }
        captureObjectNumbers?.Invoke(new System.Collections.ObjectModel.ReadOnlyDictionary<int, int>(numberMap));

        var context = new PdfPageExtractor.SerializationContext(
            numberMap,
            pagesObjectId: 0,
            new Dictionary<int, Dictionary<string, PdfObject>>(),
            objects,
            preserveRawStringBytes: true,
            cancellationToken: cancellationToken,
            undefinedObjectNumbers: collector.UndefinedObjectNumbers);
        if (maximumOutputBytes.HasValue) {
            byte[] bounded = RewriteBounded(
                objects,
                reachableObjectNumbers,
                context,
                numberMap[rootObjectNumber],
                infoObjectNumber.HasValue ? numberMap[infoObjectNumber.Value] : 0,
                fileVersion,
                form,
                outputEncryption,
                permanentFileId,
                maximumOutputBytes.Value,
                cancellationToken);
            return sourceEncryption?.Protect(bounded, maximumOutputBytes,
                generatedReadOptions: PdfLoadOptions.ForGeneratedOutput(sourceReadOptions, sourcePdf, bounded, getGeneratedOutputGrowth?.Invoke() ?? default),
                cancellationToken: cancellationToken) ?? bounded;
        }

        var serializedObjects = new List<byte[]>(reachableObjectNumbers.Count);
        long serializedObjectBytes = 0L;
        for (int i = 0; i < reachableObjectNumbers.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            int sourceObjectNumber = reachableObjectNumbers[i];
            byte[] serializedObject = PdfPageExtractor.SerializeIndirectObject(i + 1, objects[sourceObjectNumber].ReadOnlyValue, context);
            serializedObjectBytes = AddWithinOutputLimit(serializedObjectBytes, serializedObject.LongLength, maximumOutputBytes: null);
            serializedObjects.Add(serializedObject);
        }

        int rewrittenRootObjectNumber = numberMap[rootObjectNumber];
        int rewrittenInfoObjectNumber = infoObjectNumber.HasValue ? numberMap[infoObjectNumber.Value] : 0;
        byte[] output = permanentFileId == null
            ? PdfFileAssembler.Assemble(
                serializedObjects,
                rewrittenRootObjectNumber,
                rewrittenInfoObjectNumber,
                fileVersion,
                outputEncryption,
                form: form,
                cancellationToken: cancellationToken)
            : PdfFileAssembler.AssemblePreservingPermanentId(
                serializedObjects,
                rewrittenRootObjectNumber,
                rewrittenInfoObjectNumber,
                fileVersion,
                outputEncryption,
                permanentFileId,
                form: form,
                cancellationToken: cancellationToken);
        return sourceEncryption?.Protect(output,
            generatedReadOptions: PdfLoadOptions.ForGeneratedOutput(sourceReadOptions, sourcePdf, output, getGeneratedOutputGrowth?.Invoke() ?? default),
            cancellationToken: cancellationToken) ?? output;
    }

    internal static Dictionary<int, PdfIndirectObject> ForkObjects(Dictionary<int, PdfIndirectObject> source, List<PdfIndirectObject>? copied = null) {
        var objects = new Dictionary<int, PdfIndirectObject>(source.Count);
        foreach (KeyValuePair<int, PdfIndirectObject> entry in source) objects.Add(entry.Key, entry.Value.Fork(copied));
        return objects;
    }

    private static byte[] RewriteBounded(
        Dictionary<int, PdfIndirectObject> objects,
        IReadOnlyList<int> reachableObjectNumbers,
        PdfPageExtractor.SerializationContext context,
        int rewrittenRootObjectNumber,
        int rewrittenInfoObjectNumber,
        PdfFileVersion fileVersion,
        PdfFileForm form,
        PdfStandardEncryptionOptions? outputEncryption,
        byte[]? permanentFileId,
        long maximumOutputBytes,
        CancellationToken cancellationToken) {
        using var serializedObjects = new PdfObjectStore(memoryLimitBytes: 0L);
        long serializedObjectBytes = 0L;
        byte[] suffix = PdfEncoding.Latin1GetBytes("endobj\n");
        for (int i = 0; i < reachableObjectNumbers.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            int rewrittenObjectNumber = i + 1;
            PdfObject value = objects[reachableObjectNumbers[i]].ReadOnlyValue;
            // An object that goes into an object stream has no written size of its own; the bounded output checks those.
            bool packed = form == PdfFileForm.ObjectStreams && value is not PdfStream;
            if (!packed) {
                PdfPageExtractor.EnsureSerializedIndirectObjectWithinLimit(
                    value,
                    context,
                    rewrittenObjectNumber,
                    maximumOutputBytes - serializedObjectBytes);
            }
            byte[] body = PdfPageExtractor.SerializeObject(value, context);
            byte[] prefix = PdfEncoding.Latin1GetBytes(
                rewrittenObjectNumber.ToString(CultureInfo.InvariantCulture) + " 0 obj\n");
            if (!packed) {
                long objectBytes = AddWithinOutputLimit(prefix.LongLength, body.LongLength, maximumOutputBytes);
                objectBytes = AddWithinOutputLimit(objectBytes, suffix.LongLength, maximumOutputBytes);
                serializedObjectBytes = AddWithinOutputLimit(serializedObjectBytes, objectBytes, maximumOutputBytes);
            }
            serializedObjects.AddSegments(prefix, body, suffix);
        }

        using FileStream output = PdfTemporaryFile.Create(".rewrite", FileOptions.RandomAccess, out _);
        using var boundedOutput = new PdfBoundedWriteStream(
            output,
            maximumOutputBytes,
            "The rewritten PDF exceeds the configured output limit.");
        if (permanentFileId == null) {
            PdfFileAssembler.Assemble(
                boundedOutput,
                serializedObjects,
                rewrittenRootObjectNumber,
                rewrittenInfoObjectNumber,
                fileVersion,
                outputEncryption,
                objectMemoryLimitBytes: 0L,
                form: form,
                cancellationToken: cancellationToken);
        } else {
            PdfFileAssembler.AssemblePreservingPermanentId(
                boundedOutput,
                serializedObjects,
                rewrittenRootObjectNumber,
                rewrittenInfoObjectNumber,
                fileVersion,
                outputEncryption,
                permanentFileId,
                objectMemoryLimitBytes: 0L,
                form: form,
                cancellationToken: cancellationToken);
        }
        boundedOutput.Flush();
        return ReadBoundedOutput(output, maximumOutputBytes, cancellationToken);
    }

    private static byte[] ReadBoundedOutput(
        FileStream output,
        long maximumOutputBytes,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfOutputLimitExceeded(output.Length, maximumOutputBytes);
        if (output.Length > int.MaxValue) {
            throw new InvalidDataException("The rewritten PDF exceeds the supported in-memory result size.");
        }
        var bytes = new byte[(int)output.Length];
        output.Position = 0L;
        int read = 0;
        while (read < bytes.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = output.Read(bytes, read, bytes.Length - read);
            if (count == 0) throw new EndOfStreamException("The temporary rewritten PDF ended unexpectedly.");
            read += count;
        }
        return bytes;
    }

    private static long AddWithinOutputLimit(long current, long added, long? maximumOutputBytes) {
        long total = current > long.MaxValue - added ? long.MaxValue : current + added;
        ThrowIfOutputLimitExceeded(total, maximumOutputBytes);
        return total;
    }

    private static void ThrowIfOutputLimitExceeded(long observedBytes, long? maximumOutputBytes) {
        if (maximumOutputBytes.HasValue && observedBytes > maximumOutputBytes.Value) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The rewritten PDF exceeds the configured output limit.");
        }
    }

    private static bool CatalogDeclaresAtLeast(
        PdfDictionary? catalog,
        Dictionary<int, PdfIndirectObject> objects,
        PdfFileVersion minimumVersion) {
        string? version = catalog != null &&
            catalog.Items.TryGetValue("Version", out PdfObject? versionObject) &&
            TryResolveReferenceChain(objects, versionObject, out PdfObject? resolvedVersion) &&
            resolvedVersion is PdfName versionName
                ? versionName.Name
                : null;
        return version != null && PdfFileAssembler.ParseHeaderVersionOrDefault(version) >= minimumVersion;
    }

    private static bool TryResolveReferenceChain(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject? value,
        out PdfObject? resolved) {
        var visited = new HashSet<(int ObjectNumber, int Generation)>();
        resolved = value;
        while (resolved is PdfReference reference) {
            if (!visited.Add((reference.ObjectNumber, reference.Generation)) ||
                !objects.TryGetValue(reference.ObjectNumber, out PdfIndirectObject? indirect) ||
                indirect.Generation != reference.Generation) {
                resolved = null;
                return false;
            }
            resolved = indirect.Value;
        }
        return true;
    }

    private static int RequireRootObjectNumber(
        PdfDocumentSecurityInfo security,
        Dictionary<int, PdfIndirectObject> objects) {
        if (!security.RootObjectNumber.HasValue ||
            !objects.TryGetValue(security.RootObjectNumber.Value, out PdfIndirectObject? root) ||
            root.Value is not PdfDictionary) {
            throw new InvalidOperationException("The active PDF trailer does not reference a readable catalog object.");
        }

        return security.RootObjectNumber.Value;
    }

    private static int? FindInfoObjectNumber(
        PdfDocumentSecurityInfo security,
        Dictionary<int, PdfIndirectObject> objects) {
        return security.InfoObjectNumber.HasValue && objects.ContainsKey(security.InfoObjectNumber.Value)
            ? security.InfoObjectNumber
            : null;
    }

}
