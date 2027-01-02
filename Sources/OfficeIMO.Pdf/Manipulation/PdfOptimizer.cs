using OfficeIMO.Core.Internal;
using System.Security.Cryptography;

namespace OfficeIMO.Pdf;

/// <summary>Applies dependency-free PDF optimization actions, lossless unless the options allow images to be reduced.</summary>
internal static partial class PdfOptimizer {
    /// <summary>Optimizes a PDF byte array with lossless actions.</summary>
    public static PdfOptimizationActionResult Optimize(byte[] pdf, PdfOptimizationOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return Optimize(pdf, options, readOptions: null);
    }

    internal static PdfOptimizationActionResult Optimize(
        byte[] pdf,
        PdfOptimizationOptions? options,
        PdfLoadOptions? readOptions) {
        PreparedRewrite prepared = Prepare(pdf, options, readOptions);
        PdfOptimizationOptions effectiveOptions = prepared.Options;
        System.Threading.CancellationToken cancellationToken = effectiveOptions.CancellationToken;
        PdfOptimizationReport reportBefore = PdfDiagnostics.AnalyzeOptimization(pdf, readOptions, cancellationToken);
        List<PdfOptimizationAction> actions = prepared.Actions;
        List<PdfOptimizationSkippedAction> skippedActions = prepared.SkippedActions;
        byte[] candidate;
        PdfImageCompressionStep? images;
        try {
            candidate = BuildCandidate(prepared, out images);
        } catch (OfficeLimitExceededException exception) when (OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception)) {
            if (CanReturnOriginalAfterCandidateOutputLimit(pdf, effectiveOptions)) {
                cancellationToken.ThrowIfCancellationRequested();
                skippedActions.Add(new PdfOptimizationSkippedAction(
                    "KeepOriginal",
                    0,
                    pdf.LongLength,
                    "CandidateOutputLimit",
                    "The optimized candidate exceeded the configured output limit, so the original within-limit PDF was retained."));
                long candidateLengthLowerBound = effectiveOptions.MaxOutputBytes!.Value == long.MaxValue
                    ? long.MaxValue
                    : effectiveOptions.MaxOutputBytes.Value + 1L;
                PdfRewritePreservationOptions originalPreservationOptions = CreatePreservationOptions(pdf, readOptions, effectiveOptions);
                PdfRewritePreservationReport originalPreservation = PdfRewritePreservation.AssertPreserved(
                    pdf,
                    pdf,
                    originalPreservationOptions,
                    cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                return new PdfOptimizationActionResult(
                    (byte[])pdf.Clone(),
                    pdf.LongLength,
                    pdf.LongLength,
                    candidateLengthLowerBound,
                    reportBefore,
                    reportBefore,
                    actions.AsReadOnly(),
                    skippedActions.AsReadOnly(),
                    originalPreservation,
                    effectiveOptions.Profile,
                    effectiveOptions.XrefFormat,
                    effectiveOptions.UseObjectStreams,
                    effectiveOptions.Linearize,
                    returnedOriginal: true,
                    readOptions: readOptions,
                    targetSizeReached: FitsTarget(pdf.LongLength, effectiveOptions));
            }
            throw new InvalidOperationException(exception.Message, exception);
        }
        if (effectiveOptions.Linearize) actions.Add(new PdfOptimizationAction("Linearize", 0, pdf.LongLength, candidate.LongLength, "Reordered the document into two cross-reference sections with page and shared-object hint tables for Fast Web View."));
        if (effectiveOptions.UseObjectStreams) actions.Add(new PdfOptimizationAction("PackObjectStreams", 0, 0, 0, "Packed eligible non-stream objects into PDF 1.5 object streams."));
        if (effectiveOptions.XrefFormat == PdfOptimizationXrefFormat.XrefStream) actions.Add(new PdfOptimizationAction("WriteXrefStream", 0, 0, 0, "Emitted a PDF 1.5 cross-reference stream."));
        PdfLoadOptions candidateReadOptions = PdfLoadOptions.WithMinimumInputBytes(readOptions, candidate.LongLength);
        PdfOptimizationReport reportAfter = PdfDiagnostics.AnalyzeOptimization(candidate, candidateReadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfRewritePreservationOptions preservationOptions = CreatePreservationOptions(pdf, readOptions, effectiveOptions, candidateReadOptions);
        PdfRewritePreservationReport candidatePreservation = PdfRewritePreservation.AssertPreserved(
            pdf,
            candidate,
            preservationOptions,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (!effectiveOptions.Linearize && effectiveOptions.KeepOriginalWhenNotSmaller && candidate.Length >= pdf.Length) {
            PdfRewritePreservationReport originalPreservation = PdfRewritePreservation.AssertPreserved(
                pdf,
                pdf,
                preservationOptions,
                cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return new PdfOptimizationActionResult(
                (byte[])pdf.Clone(),
                pdf.LongLength,
                pdf.LongLength,
                candidate.LongLength,
                reportBefore,
                reportAfter,
                actions.AsReadOnly(),
                skippedActions.AsReadOnly(),
                originalPreservation,
                effectiveOptions.Profile,
                effectiveOptions.XrefFormat,
                effectiveOptions.UseObjectStreams,
                effectiveOptions.Linearize,
                returnedOriginal: true,
                readOptions: readOptions,
                targetSizeReached: FitsTarget(pdf.LongLength, effectiveOptions));
        }

        return new PdfOptimizationActionResult(
            candidate,
            pdf.LongLength,
            candidate.LongLength,
            candidate.LongLength,
            reportBefore,
            reportAfter,
            actions.AsReadOnly(),
            skippedActions.AsReadOnly(),
            candidatePreservation,
            effectiveOptions.Profile,
            effectiveOptions.XrefFormat,
            effectiveOptions.UseObjectStreams,
            effectiveOptions.Linearize,
            returnedOriginal: false,
            readOptions: readOptions,
            targetSizeReached: FitsTarget(candidate.LongLength, effectiveOptions),
            images: images);
    }

    /// <summary>Validates the source and applies every lossless object change, which leaves only the images and the file layout to decide.</summary>
    private static PreparedRewrite Prepare(byte[] pdf, PdfOptimizationOptions? options, PdfLoadOptions? readOptions) {
        Guard.NotNull(pdf, nameof(pdf));
        PdfOptimizationOptions effectiveOptions = (options ?? new PdfOptimizationOptions()).Clone();
        System.Threading.CancellationToken cancellationToken = effectiveOptions.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        if (effectiveOptions.MinStreamCompressionBytes < 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Minimum stream compression size cannot be negative.");
        }
        if (effectiveOptions.MaxDecodedImageBytes <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Maximum decoded image bytes must be positive.");
        if (effectiveOptions.MaxTotalDecodedImageBytes <= 0) throw new ArgumentOutOfRangeException(nameof(options), "Maximum total decoded image bytes must be positive.");
        if (effectiveOptions.MaxOutputBytes <= 0L) throw new ArgumentOutOfRangeException(nameof(options), "Maximum output bytes must be positive.");
        if (effectiveOptions.TargetSizeBytes <= 0L) throw new ArgumentOutOfRangeException(nameof(options), "Target size must be positive.");
        _ = PdfImageCompressionStep.ForQuality(effectiveOptions.ImageQuality);
        if (effectiveOptions.XrefFormat != PdfOptimizationXrefFormat.ClassicTable && effectiveOptions.XrefFormat != PdfOptimizationXrefFormat.XrefStream) throw new ArgumentOutOfRangeException(nameof(options), "Unsupported optimization xref format.");
        if (effectiveOptions.UseObjectStreams) effectiveOptions.XrefFormat = PdfOptimizationXrefFormat.XrefStream;
        if (effectiveOptions.Linearize && (effectiveOptions.UseObjectStreams || effectiveOptions.XrefFormat != PdfOptimizationXrefFormat.ClassicTable)) {
            throw new NotSupportedException("OfficeIMO.Pdf linearization currently requires classic cross-reference tables without object streams.");
        }

        PdfDocumentProbe probe = PdfInspector.Probe(pdf, readOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (probe.Security.HasEncryption) {
            throw new NotSupportedException("Encrypted PDF files are not supported for optimization by OfficeIMO.Pdf yet.");
        }

        _ = PdfMutationPlanner.RequireFullRewrite(pdf, PdfMutationOperation.Optimize, readOptions, cancellationToken: cancellationToken);

        var (objects, trailerRaw) = PdfSyntax.ParseObjects(pdf, readOptions, out _, out _, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        int catalogObjectNumber = FindCatalogObjectNumber(objects, trailerRaw);
        if (catalogObjectNumber <= 0) {
            throw new ArgumentException("PDF does not contain a readable catalog.", nameof(pdf));
        }

        var actions = new List<PdfOptimizationAction>();
        var skippedActions = new List<PdfOptimizationSkippedAction>();
        PdfReadDocument source = PdfReadDocument.Open(pdf, readOptions, cancellationToken);
        int? infoObjectNumber = probe.Security.InfoObjectNumber;
        ReplaceUndefinedReferences(pdf, source, objects, effectiveOptions.RemoveUnreferencedObjects
            ? new[] { catalogObjectNumber, infoObjectNumber ?? catalogObjectNumber } : objects.Keys.ToArray(), cancellationToken);
        var optimizedObjects = new Dictionary<int, PdfIndirectObject>(objects);
        ValidateConformanceSettings(source.UncheckedXmpMetadata,
            source.CatalogDictionary?.Items.ContainsKey("Metadata") == true, effectiveOptions);
        HashSet<PdfStream> preservedStreams = FindPreservedStreams(objects, cancellationToken);
        if (effectiveOptions.CompressUnfilteredStreams) {
            CompressUnfilteredStreams(optimizedObjects, preservedStreams, effectiveOptions, actions, skippedActions);
        }

        var replacedImages = new Dictionary<int, int>();
        if (effectiveOptions.DeduplicateIdenticalStreams) {
            DeduplicateIdenticalStreams(optimizedObjects, actions, replacedImages, cancellationToken);
        }

        if (effectiveOptions.DeduplicateImages) DeduplicateImages(optimizedObjects, effectiveOptions, actions, skippedActions, replacedImages);
        if (effectiveOptions.DeduplicateFonts) DeduplicateTypedDictionaries(optimizedObjects, "Font", "DeduplicateFont", actions, cancellationToken);
        if (effectiveOptions.DeduplicateResources) DeduplicateResourceDictionaries(optimizedObjects, actions, cancellationToken);

        if (effectiveOptions.RemoveUnreferencedObjects) {
            RemoveUnreferencedObjects(optimizedObjects, catalogObjectNumber, infoObjectNumber, actions, cancellationToken);
        }
        new PdfBilevelImageCompressor(source, optimizedObjects, effectiveOptions).Apply(preservedStreams, actions, skippedActions);
        cancellationToken.ThrowIfCancellationRequested();

        return new PreparedRewrite(pdf, source, optimizedObjects, catalogObjectNumber, infoObjectNumber, BuildSafeTrailerIdEntry(pdf),
            replacedImages, effectiveOptions, actions, skippedActions);
    }

    private static bool CanReturnOriginalAfterCandidateOutputLimit(
        byte[] pdf,
        PdfOptimizationOptions options) =>
        !options.Linearize &&
        options.KeepOriginalWhenNotSmaller &&
        options.MaxOutputBytes.HasValue &&
        pdf.LongLength <= options.MaxOutputBytes.Value;

    private static PdfRewritePreservationOptions CreatePreservationOptions(
        byte[] source,
        PdfLoadOptions? readOptions,
        PdfOptimizationOptions options,
        PdfLoadOptions? rewrittenReadOptions = null) =>
        new() {
            OriginalReadOptions = readOptions,
            RewrittenReadOptions = rewrittenReadOptions ?? readOptions,
            PreserveRevisionStructure = false,
            WriterFileVersion = PdfPageExtractor.GetSourceFileVersion(source),
            PreserveDocumentVersionState = !options.UseObjectStreams && options.XrefFormat == PdfOptimizationXrefFormat.ClassicTable
        };

    /// <summary>Optimizes a PDF byte array with a named deterministic profile.</summary>
    public static PdfOptimizationActionResult Optimize(byte[] pdf, PdfOptimizationProfile profile) => Optimize(pdf, PdfOptimizationOptions.Create(profile));

    internal static PdfOptimizationActionResult Optimize(
        byte[] pdf,
        PdfOptimizationProfile profile,
        PdfLoadOptions? readOptions) =>
        Optimize(pdf, PdfOptimizationOptions.Create(profile), readOptions);

    /// <summary>Optimizes a PDF file with lossless actions.</summary>
    public static PdfOptimizationActionResult Optimize(string path, PdfOptimizationOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return Optimize(path, options, readOptions: null);
    }

    /// <summary>Optimizes a bounded file snapshot using caller-selected read limits and credentials.</summary>
    internal static PdfOptimizationActionResult Optimize(string path, PdfOptimizationOptions? options, PdfLoadOptions? readOptions) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        System.Threading.CancellationToken cancellationToken = options?.CancellationToken ?? default;
        return Optimize(PdfDocumentSource.FromPath(path, readOptions, cancellationToken).Bytes, options, readOptions);
    }

    /// <summary>Optimizes a readable PDF stream from its current position with lossless actions.</summary>
    public static PdfOptimizationActionResult Optimize(Stream stream, PdfOptimizationOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return Optimize(stream, options, readOptions: null);
    }

    /// <summary>Optimizes remaining stream content with caller-selected limits, without closing the caller stream.</summary>
    internal static PdfOptimizationActionResult Optimize(Stream stream, PdfOptimizationOptions? options, PdfLoadOptions? readOptions) {
        System.Threading.CancellationToken cancellationToken = options?.CancellationToken ?? default;
        return Optimize(PdfDocumentSource.FromRemainingStream(stream, readOptions, cancellationToken).Bytes, options, readOptions);
    }

    /// <summary>Optimizes a PDF file and writes the result to another file.</summary>
    public static PdfOptimizationActionResult Optimize(string inputPath, string outputPath, PdfOptimizationOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return Optimize(inputPath, outputPath, options, readOptions: null);
    }

    /// <summary>Optimizes bounded file input and observes cancellation during staged output before atomic publication.</summary>
    internal static PdfOptimizationActionResult Optimize(string inputPath, string outputPath, PdfOptimizationOptions? options, PdfLoadOptions? readOptions) {
        Guard.NotNullOrWhiteSpace(inputPath, nameof(inputPath));
        Guard.NotNull(outputPath, nameof(outputPath));

        PdfOptimizationActionResult result = Optimize(inputPath, options, readOptions);
        string? directory = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(directory)) {
            Directory.CreateDirectory(directory);
        }

        CancellationToken cancellationToken = options?.CancellationToken ?? default;
        OfficeFileCommit.Write(outputPath, stream => OfficeStreamWriter.CopyBytes(stream, result.Bytes, cancellationToken), cancellationToken);
        return result;
    }

    private static void CompressUnfilteredStreams(
        Dictionary<int, PdfIndirectObject> objects,
        HashSet<PdfStream> preservedStreams,
        PdfOptimizationOptions options,
        List<PdfOptimizationAction> actions,
        List<PdfOptimizationSkippedAction> skippedActions) {
        foreach (int objectNumber in objects.Keys.OrderBy(static key => key).ToArray()) {
            options.CancellationToken.ThrowIfCancellationRequested();
            PdfIndirectObject indirect = objects[objectNumber];
            if (indirect.Value is not PdfStream stream) {
                continue;
            }

            if (preservedStreams.Contains(stream)) {
                skippedActions.Add(new PdfOptimizationSkippedAction("CompressStream", objectNumber,
                    stream.Data.LongLength, "PreserveConformanceStream",
                    "Preserved metadata, embedded-file or output-intent stream bytes and filters."));
                continue;
            }

            if (stream.Data.Length < options.MinStreamCompressionBytes) {
                skippedActions.Add(new PdfOptimizationSkippedAction(
                    "CompressStream",
                    objectNumber,
                    stream.Data.LongLength,
                    "BelowMinimumSize",
                    "Skipped unfiltered stream because it is below the configured minimum compression size."));
                continue;
            }

            if (stream.Dictionary.Items.ContainsKey("Filter")) {
                skippedActions.Add(new PdfOptimizationSkippedAction(
                    "CompressStream",
                    objectNumber,
                    stream.Data.LongLength,
                    "AlreadyFiltered",
                    "Skipped stream because it already declares a filter."));
                continue;
            }

            byte[] compressed = CompressFlate(stream.Data, options.CancellationToken);
            if (compressed.Length >= stream.Data.Length) {
                skippedActions.Add(new PdfOptimizationSkippedAction(
                    "CompressStream",
                    objectNumber,
                    stream.Data.LongLength,
                    "NotSmaller",
                    "Skipped unfiltered stream because FlateDecode output was not smaller."));
                continue;
            }

            PdfDictionary dictionary = CloneStreamDictionaryForFlate(stream.Dictionary);
            objects[objectNumber] = new PdfIndirectObject(
                indirect.ObjectNumber,
                indirect.Generation,
                new PdfStream(dictionary, compressed));
            actions.Add(new PdfOptimizationAction(
                "CompressStream",
                objectNumber,
                stream.Data.LongLength,
                compressed.LongLength,
                "Compressed unfiltered stream with FlateDecode."));
        }
    }

    private static PdfDictionary CloneStreamDictionaryForFlate(PdfDictionary source) {
        var dictionary = new PdfDictionary();
        foreach (KeyValuePair<string, PdfObject> entry in source.Items) {
            if (string.Equals(entry.Key, "Length", StringComparison.Ordinal) ||
                string.Equals(entry.Key, "Filter", StringComparison.Ordinal) ||
                string.Equals(entry.Key, "DecodeParms", StringComparison.Ordinal)) {
                continue;
            }

            dictionary.Items[entry.Key] = entry.Value;
        }

        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        return dictionary;
    }

    private static byte[] CompressFlate(byte[] data, CancellationToken cancellationToken) {
        return PdfFlateEncoder.Compress(data, cancellationToken);
    }

    private static void DeduplicateIdenticalStreams(
        Dictionary<int, PdfIndirectObject> objects,
        List<PdfOptimizationAction> actions,
        Dictionary<int, int> replacedObjects,
        System.Threading.CancellationToken cancellationToken) {
        var numberMap = objects.Keys.ToDictionary(static id => id, static id => id);
        var context = new PdfPageExtractor.SerializationContext(numberMap, pagesObjectId: 0, new Dictionary<int, Dictionary<string, PdfObject>>(), objects);
        var streamGroups = new Dictionary<string, List<int>>(StringComparer.Ordinal);
        foreach (KeyValuePair<int, PdfIndirectObject> entry in objects.OrderBy(static item => item.Key)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (entry.Value.Value is not PdfStream) {
                continue;
            }

            byte[] serialized = PdfPageExtractor.SerializeObject(entry.Value.Value, context);
            string fingerprint = Convert.ToBase64String(serialized);
            if (!streamGroups.TryGetValue(fingerprint, out List<int>? group)) {
                group = new List<int>();
                streamGroups[fingerprint] = group;
            }

            group.Add(entry.Key);
        }

        var replacements = new Dictionary<int, PdfReference>();
        foreach (List<int> group in streamGroups.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (group.Count < 2) {
                continue;
            }

            int keeper = group[0];
            int keeperGeneration = objects.TryGetValue(keeper, out PdfIndirectObject? keeperObject) ? keeperObject.Generation : 0;
            for (int i = 1; i < group.Count; i++) {
                replacements[group[i]] = new PdfReference(keeper, keeperGeneration);
            }
        }

        if (replacements.Count == 0) {
            return;
        }

        foreach (int objectNumber in objects.Keys.OrderBy(static key => key).ToArray()) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfIndirectObject indirect = objects[objectNumber];
            PdfObject rewritten = ReplaceReferences(indirect.Value, replacements);
            if (!ReferenceEquals(rewritten, indirect.Value)) {
                objects[objectNumber] = new PdfIndirectObject(indirect.ObjectNumber, indirect.Generation, rewritten);
            }
        }

        foreach (KeyValuePair<int, PdfReference> replacement in replacements.OrderBy(static item => item.Key)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!objects.TryGetValue(replacement.Key, out PdfIndirectObject? duplicate)) {
                continue;
            }

            long originalLength = EstimateObjectLength(duplicate);
            objects.Remove(replacement.Key);
            replacedObjects[replacement.Key] = replacement.Value.ObjectNumber;
            actions.Add(new PdfOptimizationAction(
                "DeduplicateStream",
                replacement.Key,
                originalLength,
                0,
                "Rewrote references to duplicate stream object " + replacement.Key.ToString(System.Globalization.CultureInfo.InvariantCulture) + " to use object " + replacement.Value.ObjectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + "."));
        }
    }

    private static PdfObject ReplaceReferences(PdfObject value, IReadOnlyDictionary<int, PdfReference> replacements) {
        if (value is PdfReference reference &&
            replacements.TryGetValue(reference.ObjectNumber, out PdfReference? replacementReference) &&
            replacementReference is not null) {
            return replacementReference;
        }

        if (value is PdfArray array) {
            for (int i = 0; i < array.Items.Count; i++) {
                array.Items[i] = ReplaceReferences(array.Items[i], replacements);
            }

            return value;
        }

        if (value is PdfDictionary dictionary) {
            ReplaceReferences(dictionary, replacements);
            return value;
        }

        if (value is PdfStream stream) {
            ReplaceReferences(stream.Dictionary, replacements);
            return value;
        }

        return value;
    }

    private static void ReplaceReferences(PdfDictionary dictionary, IReadOnlyDictionary<int, PdfReference> replacements) {
        foreach (string key in dictionary.Items.Keys.ToArray()) {
            dictionary.Items[key] = ReplaceReferences(dictionary.Items[key], replacements);
        }
    }

    private static string BuildSafeTrailerIdEntry(byte[] sourcePdf) {
#if NET6_0_OR_GREATER
        byte[] digest = SHA256.HashData(sourcePdf);
#else
        using SHA256 sha256 = SHA256.Create();
        byte[] digest = sha256.ComputeHash(sourcePdf);
#endif
        var identifier = new byte[16];
        Buffer.BlockCopy(digest, 0, identifier, 0, identifier.Length);
        string encoded = PdfSyntaxEscaper.HexString(identifier);
        return " /ID [" + encoded + " " + encoded + "]";
    }

    /// <summary>Writes null for references from the <paramref name="written"/> objects to ones that the file never defines. Planning refuses pages that refer to one.</summary>
    private static void ReplaceUndefinedReferences(byte[] pdf, PdfReadDocument source, Dictionary<int, PdfIndirectObject> objects, int[] written, CancellationToken cancellationToken) {
        var collector = new PdfPageExtractor.ObjectCollector(objects, undefinedReferencesAreNull: true, cancellationToken: cancellationToken);
        foreach (int number in written) {
            if (objects.TryGetValue(number, out PdfIndirectObject? item)) collector.CollectObjectGraph(new PdfReference(number, item.Generation));
        }
        if (collector.UndefinedObjectNumbers.Count == 0) return;
        source.RequireUndefined(pdf, collector.UndefinedObjectNumbers, cancellationToken);
        PdfRedactionApplier.NormalizeUndefinedRedactionReferences(objects, cancellationToken);
    }

    private static byte[] RewriteAllObjects(Dictionary<int, PdfIndirectObject> objects, int catalogObjectNumber, int? infoObjectNumber, byte[] sourcePdf, string trailerIdEntry, PdfOptimizationOptions options) {
        if (options.Linearize) {
            return PdfLinearizationFileAssembler.Assemble(objects, catalogObjectNumber, infoObjectNumber, sourcePdf, trailerIdEntry, options);
        }

        int[] sourceIds = objects.Keys.OrderBy(static id => id).ToArray();
        Dictionary<int, int> numberMap = NumberObjects(sourceIds);
        PdfPageExtractor.SerializationContext context = CreateSerializationContext(objects, numberMap);
        var bodies = new List<byte[]>(sourceIds.Length + 1);
        long serializedBodyBytes = 0L;
        foreach (int sourceId in sourceIds) {
            options.CancellationToken.ThrowIfCancellationRequested();
            byte[] body = PdfPageExtractor.SerializeObject(objects[sourceId].Value, context);
            serializedBodyBytes = AddWithinOptimizationOutputLimit(serializedBodyBytes, body.LongLength, options.MaxOutputBytes);
            bodies.Add(body);
        }

        int infoId = infoObjectNumber.HasValue && numberMap.TryGetValue(infoObjectNumber.Value, out int mappedInfo)
            ? mappedInfo : 0;

        PdfFileVersion fileVersion = PdfPageExtractor.GetSourceFileVersion(sourcePdf);
        return PdfOptimizationFileAssembler.Assemble(bodies, numberMap[catalogObjectNumber], infoId, fileVersion, options, trailerIdEntry);
    }

    private static Dictionary<int, int> NumberObjects(int[] sourceIds) {
        var numberMap = new Dictionary<int, int>(sourceIds.Length);
        for (int i = 0; i < sourceIds.Length; i++) numberMap[sourceIds[i]] = i + 1;
        return numberMap;
    }

    /// <summary>The numbering objects are written with, so that their length can be known before the file is.</summary>
    internal static PdfPageExtractor.SerializationContext CreateSerializationContext(Dictionary<int, PdfIndirectObject> objects, Dictionary<int, int>? numberMap = null) =>
        new(numberMap ?? NumberObjects(objects.Keys.OrderBy(static id => id).ToArray()), pagesObjectId: 0, new Dictionary<int, Dictionary<string, PdfObject>>(), objects);

    private static long AddWithinOptimizationOutputLimit(long current, long added, long? maximumOutputBytes) {
        long total = checked(current + added);
        if (maximumOutputBytes.HasValue && total > maximumOutputBytes.Value) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The optimized PDF exceeded the configured output limit while it was being serialized.");
        }
        return total;
    }

    private static void RemoveUnreferencedObjects(
        Dictionary<int, PdfIndirectObject> objects,
        int catalogObjectNumber,
        int? infoObjectNumber,
        List<PdfOptimizationAction> actions,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var reachable = new HashSet<int>();
        CollectReachableObjectNumbers(objects, new PdfReference(catalogObjectNumber, objects[catalogObjectNumber].Generation), reachable);
        if (infoObjectNumber.HasValue && objects.TryGetValue(infoObjectNumber.Value, out PdfIndirectObject? info)) {
            CollectReachableObjectNumbers(objects, new PdfReference(info.ObjectNumber, info.Generation), reachable);
        }
        foreach (int objectNumber in objects.Keys.OrderBy(static key => key).ToArray()) {
            cancellationToken.ThrowIfCancellationRequested();
            if (reachable.Contains(objectNumber)) {
                continue;
            }

            long originalLength = EstimateObjectLength(objects[objectNumber]);
            objects.Remove(objectNumber);
            actions.Add(new PdfOptimizationAction(
                "RemoveUnreferencedObject",
                objectNumber,
                originalLength,
                0,
                "Removed indirect object that is not reachable from the document catalog."));
        }
    }

    private static void CollectReachableObjectNumbers(
        Dictionary<int, PdfIndirectObject> objects,
        PdfObject? value,
        HashSet<int> reachable) {
        if (value is null) return;
        var pending = new Stack<PdfObject>();
        pending.Push(value);
        while (pending.Count > 0) {
            PdfObject current = pending.Pop();
            if (current is PdfReference reference) {
                if (PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject? indirect) &&
                    reachable.Add(indirect.ObjectNumber)) {
                    pending.Push(indirect.Value);
                }
                continue;
            }

            if (current is PdfArray array) {
                for (int i = array.Items.Count - 1; i >= 0; i--) pending.Push(array.Items[i]);
                continue;
            }

            PdfDictionary? dictionary = current is PdfStream stream
                ? stream.Dictionary
                : current as PdfDictionary;
            if (dictionary != null) {
                foreach (PdfObject child in dictionary.Items.Values) pending.Push(child);
            }
        }
    }

    private static long EstimateObjectLength(PdfIndirectObject indirect) {
        if (indirect.Value is PdfStream stream) {
            return stream.Data.LongLength;
        }

        return 0;
    }

    private static int FindCatalogObjectNumber(Dictionary<int, PdfIndirectObject> objects, string trailerRaw) {
        PdfDictionary? catalog = PdfSyntax.FindCatalog(objects, trailerRaw);
        if (catalog is null) {
            return 0;
        }

        foreach (KeyValuePair<int, PdfIndirectObject> entry in objects) {
            if (ReferenceEquals(entry.Value.Value, catalog)) {
                return entry.Key;
            }
        }

        return 0;
    }
}
