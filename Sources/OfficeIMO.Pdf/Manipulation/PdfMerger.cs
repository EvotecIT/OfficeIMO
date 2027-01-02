using OfficeIMO.Core.Internal;
using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>
/// Provides first-party PDF merge helpers for PDFs that can be parsed by OfficeIMO.Pdf.
/// </summary>
internal static partial class PdfMerger {
    /// <summary>
    /// Merges all pages from the supplied PDFs into one new PDF.
    /// </summary>
    public static byte[] Merge(params byte[][] pdfs) {
        return Merge((IEnumerable<byte[]>)pdfs);
    }

    /// <summary>
    /// Merges all pages from the supplied PDFs into one new PDF, applying optional source preparation first.
    /// </summary>
    public static byte[] Merge(PdfMergeOptions options, params byte[][] pdfs) {
        return Merge(options, (IEnumerable<byte[]>)pdfs);
    }

    /// <summary>
    /// Merges all pages from the supplied readable PDF streams into one new PDF.
    /// </summary>
    public static byte[] Merge(params Stream[] streams) {
        return Merge((IEnumerable<Stream>)streams);
    }

    /// <summary>
    /// Merges all pages from the supplied PDFs into one new PDF.
    /// </summary>
    public static byte[] Merge(IEnumerable<byte[]> pdfs) {
        return MergeCore(pdfs, primarySourceIndex: 0, options: null).OwnedBytes;
    }

    internal static byte[] Merge(IReadOnlyList<byte[]> pdfs, IReadOnlyList<PdfLoadOptions> readOptions) {
        Guard.NotNull(readOptions, nameof(readOptions));
        return MergeCore(pdfs, primarySourceIndex: 0, options: null, readOptions).OwnedBytes;
    }

    internal static PdfMergeResult MergeOwned(
        IReadOnlyList<byte[]> pdfs,
        IReadOnlyList<PdfLoadOptions> readOptions) {
        Guard.NotNull(readOptions, nameof(readOptions));
        return MergeCore(pdfs, primarySourceIndex: 0, options: null, readOptions);
    }

    internal static PdfMergeResult MergeOwned(
        IReadOnlyList<byte[]> pdfs,
        IReadOnlyList<PdfLoadOptions> readOptions,
        IReadOnlyList<Func<PdfReadDocument>?> readDocumentFactories,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(readOptions, nameof(readOptions));
        Guard.NotNull(readDocumentFactories, nameof(readDocumentFactories));
        return MergeCore(
            pdfs,
            primarySourceIndex: 0,
            options: null,
            readOptions,
            readDocumentFactories,
            cancellationToken: cancellationToken);
    }

    internal static PdfMergeResult MergeResult(PdfMergeOptions options, IReadOnlyList<byte[]> pdfs, IReadOnlyList<PdfLoadOptions> readOptions, CancellationToken cancellationToken = default) {
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(readOptions, nameof(readOptions));
        return MergeCore(pdfs, primarySourceIndex: 0, options, readOptions, cancellationToken: cancellationToken);
    }

    /// <summary>Merges sources whose canonical parses, when supplied, were opened from exactly these bytes and read options.</summary>
    internal static PdfMergeResult MergeResult(PdfMergeOptions options, IReadOnlyList<byte[]> pdfs, IReadOnlyList<PdfLoadOptions> readOptions,
        IReadOnlyList<Func<PdfReadDocument>?> readDocumentFactories, CancellationToken cancellationToken = default) {
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(readOptions, nameof(readOptions));
        Guard.NotNull(readDocumentFactories, nameof(readDocumentFactories));
        return MergeCore(pdfs, primarySourceIndex: 0, options, readOptions, readDocumentFactories, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Merges all pages from the supplied PDFs into one new PDF, applying optional source preparation first.
    /// </summary>
    public static byte[] Merge(PdfMergeOptions options, IEnumerable<byte[]> pdfs) {
        Guard.NotNull(options, nameof(options));
        return MergeCore(pdfs, primarySourceIndex: 0, options).OwnedBytes;
    }

    /// <summary>Merges PDFs and returns the applied document-structure policy report.</summary>
    internal static PdfMergeResult MergeResult(PdfMergeOptions options, params byte[][] pdfs) {
        return MergeResult(options, (IEnumerable<byte[]>)pdfs);
    }

    /// <summary>Merges PDFs and returns the applied document-structure policy report.</summary>
    internal static PdfMergeResult MergeResult(PdfMergeOptions options, IEnumerable<byte[]> pdfs) {
        Guard.NotNull(options, nameof(options));
        return MergeCore(pdfs, primarySourceIndex: 0, options);
    }

    internal static byte[] MergeWithPrimarySource(int primarySourceIndex, params byte[][] pdfs) {
        return MergeCore(pdfs, primarySourceIndex, options: null).OwnedBytes;
    }

    internal static byte[] MergeWithPrimarySource(
        int primarySourceIndex,
        IReadOnlyList<byte[]> pdfs,
        IReadOnlyList<PdfLoadOptions> readOptions) {
        Guard.NotNull(readOptions, nameof(readOptions));
        return MergeCore(pdfs, primarySourceIndex, options: null, readOptions).OwnedBytes;
    }

    internal static byte[] MergeWithPrimarySource(
        int primarySourceIndex,
        IReadOnlyList<byte[]> pdfs,
        IReadOnlyList<PdfLoadOptions> readOptions,
        IReadOnlyList<Func<PdfReadDocument>?> readDocumentFactories, CancellationToken cancellationToken = default) {
        Guard.NotNull(readOptions, nameof(readOptions));
        Guard.NotNull(readDocumentFactories, nameof(readDocumentFactories));
        return MergeCore(pdfs, primarySourceIndex, PageImportMergeOptions(), readOptions, readDocumentFactories, importsPages: true, cancellationToken).OwnedBytes;
    }

    internal static byte[] MergePrimaryWithInsertedPages(byte[] primaryPdf, byte[] insertedPdf, int insertBeforePageNumber) {
        return MergePrimaryWithInsertedPages(primaryPdf, insertedPdf, insertBeforePageNumber, primaryReadOptions: null);
    }

    internal static byte[] MergePrimaryWithInsertedPages(
        byte[] primaryPdf,
        byte[] insertedPdf,
        int insertBeforePageNumber,
        PdfLoadOptions? primaryReadOptions,
        PdfReadDocument? openedPrimaryDocument = null,
        PdfLoadOptions? insertedReadOptions = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(primaryPdf, nameof(primaryPdf));
        Guard.NotNull(insertedPdf, nameof(insertedPdf));

        PdfReadDocument primaryDocument = openedPrimaryDocument ?? PdfReadDocument.Open(primaryPdf, primaryReadOptions, cancellationToken);
        if (primaryDocument.AcroFormXfa is not null) {
            throw new NotSupportedException("Page insertion does not preserve XFA form packets. Flatten or remove XFA before inserting pages.");
        }

        insertedReadOptions = PdfLoadOptions.WithMinimumInputBytes(insertedReadOptions, insertedPdf.LongLength);
        PdfReadDocument insertedDocument = PdfReadDocument.Open(insertedPdf, insertedReadOptions, cancellationToken);
        if (insertedDocument.AcroFormXfa is not null) {
            throw new NotSupportedException("Page insertion does not preserve XFA form packets. Flatten or remove XFA before inserting pages.");
        }

        (_, primaryDocument) = PdfMutationPlanner.RequireFullRewriteDocument(
            primaryPdf,
            PdfMutationOperation.ImportPages,
            primaryDocument,
            primaryReadOptions, cancellationToken: cancellationToken);
        if (primaryDocument.Pages.Count == 0) {
            throw new ArgumentException("Primary PDF does not contain any pages.", nameof(primaryPdf));
        }

        if (insertBeforePageNumber < 1 || insertBeforePageNumber > primaryDocument.Pages.Count + 1) {
            throw new ArgumentOutOfRangeException(nameof(insertBeforePageNumber), "Insert-before page must be in the primary document page range.");
        }

        (_, insertedDocument) = PdfMutationPlanner.RequireFullRewriteDocument(
            insertedPdf,
            PdfMutationOperation.ExtractPages,
            insertedDocument,
            insertedReadOptions, cancellationToken: cancellationToken);
        if (insertedDocument.Pages.Count == 0) {
            throw new ArgumentException("Inserted PDF does not contain any pages.", nameof(insertedPdf));
        }
        int[] primaryPageObjectNumbers = primaryDocument.Pages.Select(page => page.ObjectNumber).ToArray();
        int[] insertedPageObjectNumbers = insertedDocument.Pages.Select(page => page.ObjectNumber).ToArray();
        var outputOrder = new List<OutputPageReference>(primaryPageObjectNumbers.Length + insertedPageObjectNumbers.Length);
        var primaryPageIndexMap = new Dictionary<int, int>();

        for (int i = 0; i < insertBeforePageNumber - 1; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            primaryPageIndexMap[primaryPageObjectNumbers[i]] = outputOrder.Count;
            outputOrder.Add(new OutputPageReference(0, primaryPageObjectNumbers[i]));
        }

        for (int i = 0; i < insertedPageObjectNumbers.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            outputOrder.Add(new OutputPageReference(1, insertedPageObjectNumbers[i]));
        }

        for (int i = insertBeforePageNumber - 1; i < primaryPageObjectNumbers.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            primaryPageIndexMap[primaryPageObjectNumbers[i]] = outputOrder.Count;
            outputOrder.Add(new OutputPageReference(0, primaryPageObjectNumbers[i]));
        }

        var importedSources = new[] {
            ImportSource(primaryPdf, 0, primaryPageObjectNumbers, 0, primaryPageIndexMap, primaryReadOptions, primaryDocument, cancellationToken: cancellationToken),
            ImportSource(insertedPdf, 1, insertedPageObjectNumbers, insertBeforePageNumber - 1, null, insertedReadOptions, insertedDocument, cancellationToken: cancellationToken)
        };
        byte[] output = WriteMerged(importedSources, primarySourceIndex: 0, outputOrder, out int outputObjectCount, out PdfFileForm outputForm, importsPages: true, cancellationToken);
        PdfLoadOptions outputReadOptions = PdfLoadOptions.ForComposedOutput(primaryDocument.ReadOptions,
            new[] { primaryDocument.ReadOptions, insertedDocument.ReadOptions }, output, outputObjectCount, outputForm);
        return ApplyMergePolicy(output, importedSources, 0, PageImportMergeOptions(), outputReadOptions,
            outputOrder.Select(page => page.SourceIndex).ToArray(), cancellationToken: cancellationToken).OwnedBytes;
    }

    // Page insertion and interleaving share the policy helpers. Keep their exception contracts
    // intact and translate only at the document merge boundary, where the source plan is known.
    private static readonly object RefusalKey = new object();

    private static Exception Refusal(string code, Exception error) {
        error.Data[RefusalKey] = code;
        return error;
    }

    private static PdfMergeResult MergeCore(
        IEnumerable<byte[]> pdfs,
        int primarySourceIndex,
        PdfMergeOptions? options,
        IReadOnlyList<PdfLoadOptions>? readOptions = null,
        IReadOnlyList<Func<PdfReadDocument>?>? readDocumentFactories = null,
        bool importsPages = false,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(pdfs, nameof(pdfs));
        cancellationToken.ThrowIfCancellationRequested();
        var sourceList = new List<byte[]>();
        foreach (byte[] source in pdfs) {
            cancellationToken.ThrowIfCancellationRequested();
            sourceList.Add(source);
        }
        byte[][] sources = sourceList.ToArray();
        if (sources.Length == 0) {
            throw new ArgumentException("At least one PDF must be supplied.", nameof(pdfs));
        }

        if (primarySourceIndex < 0 || primarySourceIndex >= sources.Length) {
            throw new ArgumentOutOfRangeException(nameof(primarySourceIndex), "Primary source index must refer to one of the supplied PDFs.");
        }

        if (readOptions is not null && readOptions.Count != sources.Length) {
            throw new ArgumentException("Read options must contain one entry for every PDF input.", nameof(readOptions));
        }
        if (readDocumentFactories is not null && readDocumentFactories.Count != sources.Length) {
            throw new ArgumentException("Read-document factories must contain one entry for every PDF input.", nameof(readDocumentFactories));
        }
        var importedSources = new List<ImportedSource>(sources.Length);
        var undrawnText = new List<PdfTextEncodingDiagnostic>();
        PdfMutationPlan? primaryPlan = null;
        int mergedPageOffset = 0;
        for (int i = 0; i < sources.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            byte[] source = sources[i];
            if (source is null) {
                throw new ArgumentException("PDF input " + i.ToString(CultureInfo.InvariantCulture) + " cannot be null.", nameof(pdfs));
            }

            PdfLoadOptions? sourceReadOptions = readOptions?[i];
            Func<PdfReadDocument>? readDocumentFactory = readDocumentFactories?[i];
            readDocumentFactory ??= () => PdfReadDocument.OpenBorrowed(
                source,
                sourceReadOptions,
                cancellationToken);
            (PdfMutationPlan sourceMergePlan, PdfReadDocument plannedDocument) =
                PdfMutationPlanner.RequireFullRewriteDocument(
                    source,
                    PdfMutationOperation.MergeDocuments,
                    readDocumentFactory,
                    sourceReadOptions,
                    cancellationToken: cancellationToken);
            if (i == primarySourceIndex) primaryPlan = sourceMergePlan;
            PdfDocumentSecurityInfo sourceSecurity = sourceMergePlan.Preflight.Probe.Security;
            PdfPermissionPolicy sourcePermissionPolicy = sourceMergePlan.Preflight.PermissionPolicy;
            try {
                ValidateXfaSourceBeforePreparation(
                    plannedDocument,
                    i,
                    primarySourceIndex,
                    options?.Policy?.Forms ?? PdfMergeStructureMode.KeepPrimary);
                byte[] plannedSource = source;
                source = PrepareMergeSource(source, options, sourceReadOptions, undrawnText, out sourceReadOptions, cancellationToken);
                importedSources.Add(ImportSource(
                    source,
                    i,
                    null,
                    mergedPageOffset,
                    null,
                    sourceReadOptions,
                    plannedDocument: ReferenceEquals(source, plannedSource) ? plannedDocument : null,
                    sourceSecurity: sourceSecurity,
                    sourcePermissionPolicy: sourcePermissionPolicy,
                    cancellationToken: cancellationToken));
            } catch (Exception error) when (error.Data[RefusalKey] is string code) {
                throw PdfMutationBlockedException.PolicyConflict(sourceMergePlan, code, error);
            } catch (Exception error) when (error.GetType() == typeof(InvalidOperationException) || error.GetType() == typeof(NotSupportedException)) {
                throw PdfMutationBlockedException.PolicyConflict(sourceMergePlan, "MergePolicy.SourceGraph", error);
            }
            mergedPageOffset += importedSources[importedSources.Count - 1].PageObjectNumbers.Length;
        }

        string blocker = importedSources.Any(source => PdfTaggedPageOrganizer.IsTagged(source.Document))
            ? "MergePolicy.TaggedStructure" : "MergePolicy.PageGraph";
        try {
            ValidateMergePolicy(importedSources, primarySourceIndex, options?.Policy ?? new PdfMergePolicy(), primaryPlan!);
            byte[] merged = WriteMerged(importedSources, primarySourceIndex, outputOrder: null, out int mergedObjectCount, out PdfFileForm mergedForm, importsPages, cancellationToken);
            PdfLoadOptions outputReadOptions = PdfLoadOptions.ForComposedOutput(
                importedSources[primarySourceIndex].Document.ReadOptions,
                importedSources.Select(static source => source.Document.ReadOptions),
                merged,
                mergedObjectCount,
                mergedForm);
            blocker = "MergePolicy.Catalog";
            return ApplyMergePolicy(merged, importedSources, primarySourceIndex, options, outputReadOptions, undrawnText: undrawnText, cancellationToken: cancellationToken);
        } catch (Exception error) when (error.Data[RefusalKey] is string code) {
            throw PdfMutationBlockedException.PolicyConflict(primaryPlan!, code, error);
        } catch (Exception error) when (error.GetType() == typeof(InvalidOperationException) || error.GetType() == typeof(NotSupportedException)) {
            throw PdfMutationBlockedException.PolicyConflict(primaryPlan!, blocker, error);
        }
    }

    /// <summary>
    /// Merges all pages from the supplied readable PDF streams into one new PDF, reading each stream from its current position.
    /// </summary>
    public static byte[] Merge(IEnumerable<Stream> streams) =>
        Merge(streams, readOptions: null, CancellationToken.None);

    /// <summary>
    /// Merges all pages from the supplied readable PDF streams into one new PDF, applying optional source preparation first.
    /// </summary>
    public static byte[] Merge(PdfMergeOptions options, IEnumerable<Stream> streams) =>
        Merge(options, streams, readOptions: null, CancellationToken.None);

    /// <summary>
    /// Merges all pages from the supplied PDFs and writes the result to <paramref name="outputStream"/>.
    /// </summary>
    public static void Merge(IEnumerable<byte[]> pdfs, Stream outputStream) {
        WriteOutput(outputStream, Merge(pdfs));
    }

    /// <summary>
    /// Merges all pages from the supplied PDFs and writes the result to <paramref name="outputStream"/>, applying optional source preparation first.
    /// </summary>
    public static void Merge(PdfMergeOptions options, IEnumerable<byte[]> pdfs, Stream outputStream) {
        WriteOutput(outputStream, Merge(options, pdfs));
    }

    /// <summary>
    /// Merges all pages from the supplied readable PDF streams and writes the result to <paramref name="outputStream"/>.
    /// </summary>
    public static void Merge(IEnumerable<Stream> streams, Stream outputStream) {
        WriteOutput(outputStream, Merge(streams));
    }

    /// <summary>
    /// Merges all pages from the supplied readable PDF streams and writes the result to <paramref name="outputStream"/>, applying optional source preparation first.
    /// </summary>
    public static void Merge(PdfMergeOptions options, IEnumerable<Stream> streams, Stream outputStream) {
        WriteOutput(outputStream, Merge(options, streams));
    }

    /// <summary>
    /// Merges PDFs from file paths and writes the result to the output path.
    /// </summary>
    public static void MergeFiles(string outputPath, params string[] inputPaths) {
        Guard.NotNull(outputPath, nameof(outputPath));
        Guard.NotNull(inputPaths, nameof(inputPaths));

        string fullOutputPath = ValidateOutputPath(outputPath);
        var merged = MergeFilesToBytes((IEnumerable<string>)inputPaths);
        var directory = Path.GetDirectoryName(fullOutputPath);
        if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
        OfficeFileCommit.WriteAllBytes(fullOutputPath, merged);
    }

    /// <summary>
    /// Merges PDFs from file paths and writes the result to the output path.
    /// </summary>
    public static void MergeFiles(IEnumerable<string> inputPaths, string outputPath) {
        Guard.NotNull(outputPath, nameof(outputPath));

        string fullOutputPath = ValidateOutputPath(outputPath);
        var merged = MergeFilesToBytes(inputPaths);
        var directory = Path.GetDirectoryName(fullOutputPath);
        if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
        OfficeFileCommit.WriteAllBytes(fullOutputPath, merged);
    }

    /// <summary>
    /// Merges PDFs from file paths and writes the result to the output path, applying optional source preparation first.
    /// </summary>
    public static void MergeFiles(PdfMergeOptions options, IEnumerable<string> inputPaths, string outputPath) {
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(outputPath, nameof(outputPath));

        string fullOutputPath = ValidateOutputPath(outputPath);
        var merged = MergeFilesToBytes(options, inputPaths);
        var directory = Path.GetDirectoryName(fullOutputPath);
        if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
        OfficeFileCommit.WriteAllBytes(fullOutputPath, merged);
    }

    /// <summary>
    /// Merges PDFs from file paths and writes the result to <paramref name="outputStream"/>.
    /// </summary>
    public static void MergeFiles(IEnumerable<string> inputPaths, Stream outputStream) {
        Guard.NotNull(outputStream, nameof(outputStream));
        if (!outputStream.CanWrite) {
            throw new ArgumentException("Stream must be writable.", nameof(outputStream));
        }

        WriteOutput(outputStream, MergeFilesToBytes(inputPaths));
    }

    /// <summary>
    /// Merges PDFs from file paths and returns the merged PDF bytes.
    /// </summary>
    public static byte[] MergeFilesToBytes(params string[] inputPaths) {
        Guard.NotNull(inputPaths, nameof(inputPaths));
        return MergeFilesToBytes((IEnumerable<string>)inputPaths);
    }

    /// <summary>
    /// Merges PDFs from file paths and returns the merged PDF bytes.
    /// </summary>
    public static byte[] MergeFilesToBytes(IEnumerable<string> inputPaths) {
        Guard.NotNull(inputPaths, nameof(inputPaths));

        var paths = inputPaths.ToArray();
        if (paths.Length == 0) {
            throw new ArgumentException("At least one input path must be supplied.", nameof(inputPaths));
        }

        var pdfs = new byte[paths.Length][];
        for (int i = 0; i < paths.Length; i++) {
            string inputPath = paths[i];
            if (inputPath is null) {
                throw new ArgumentException("Input path " + i.ToString(CultureInfo.InvariantCulture) + " cannot be null.", nameof(inputPaths));
            }

            if (string.IsNullOrWhiteSpace(inputPath)) {
                throw new ArgumentException("Input path " + i.ToString(CultureInfo.InvariantCulture) + " cannot be empty or whitespace.", nameof(inputPaths));
            }

            pdfs[i] = PdfDocumentSource.FromPath(inputPath, null).Bytes;
        }

        return Merge(pdfs);
    }

    /// <summary>
    /// Merges PDFs from file paths and returns the merged PDF bytes, applying optional source preparation first.
    /// </summary>
    public static byte[] MergeFilesToBytes(PdfMergeOptions options, IEnumerable<string> inputPaths) {
        Guard.NotNull(options, nameof(options));
        Guard.NotNull(inputPaths, nameof(inputPaths));

        var paths = inputPaths.ToArray();
        if (paths.Length == 0) {
            throw new ArgumentException("At least one input path must be supplied.", nameof(inputPaths));
        }

        var pdfs = new byte[paths.Length][];
        for (int i = 0; i < paths.Length; i++) {
            string inputPath = paths[i];
            if (inputPath is null) {
                throw new ArgumentException("Input path " + i.ToString(CultureInfo.InvariantCulture) + " cannot be null.", nameof(inputPaths));
            }

            if (string.IsNullOrWhiteSpace(inputPath)) {
                throw new ArgumentException("Input path " + i.ToString(CultureInfo.InvariantCulture) + " cannot be empty or whitespace.", nameof(inputPaths));
            }

            pdfs[i] = PdfDocumentSource.FromPath(inputPath, null).Bytes;
        }

        return Merge(options, (IEnumerable<byte[]>)pdfs);
    }

    private static byte[] PrepareMergeSource(
        byte[] source,
        PdfMergeOptions? options,
        PdfLoadOptions? readOptions,
        List<PdfTextEncodingDiagnostic> undrawnText,
        out PdfLoadOptions preparedReadOptions, CancellationToken cancellationToken, IReadOnlyCollection<int>? reportedPages = null) {
        preparedReadOptions = PdfLoadOptions.Resolve(readOptions);
        if (options is null) {
            return source;
        }

        if (options.FlattenVisualAnnotations) {
            byte[] input = source;
            source = PdfAnnotationFlattener.FlattenVisualAnnotations(input, new PdfAnnotationFlattenOptions { CancellationToken = cancellationToken, ReportedPages = reportedPages }, preparedReadOptions, out PdfGeneratedOutputGrowth growth, out _, out _, undrawnText);
            preparedReadOptions = PdfLoadOptions.ForGeneratedOutput(preparedReadOptions, input, source, growth);
        }

        if (options.ResizePages is not null) {
            byte[] input = source;
            source = PdfPageEditor.ResizePages(input, options.ResizePages, preparedReadOptions, cancellationToken);
            preparedReadOptions = PdfLoadOptions.ForGeneratedOutput(preparedReadOptions, input, source);
        }

        return source;
    }

    private static void WriteOutput(Stream outputStream, byte[] bytes) {
        Guard.NotNull(outputStream, nameof(outputStream));
        if (!outputStream.CanWrite) {
            throw new ArgumentException("Stream must be writable.", nameof(outputStream));
        }

        outputStream.Write(bytes, 0, bytes.Length);
    }

    private static string ValidateOutputPath(string outputPath) {
        Guard.NotNull(outputPath, nameof(outputPath));
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

        string fullPath;
        try {
            fullPath = Path.GetFullPath(outputPath);
        } catch (Exception ex) {
            throw new ArgumentException("Output path is invalid.", nameof(outputPath), ex);
        }

        if (Directory.Exists(fullPath) && (File.GetAttributes(fullPath) & FileAttributes.Directory) == FileAttributes.Directory) {
            throw new ArgumentException("Output path refers to a directory; a file path is required.", nameof(outputPath));
        }

        var fileName = Path.GetFileName(fullPath);
        if (string.IsNullOrEmpty(fileName)) {
            throw new ArgumentException("Output path must include a file name.", nameof(outputPath));
        }

        if (fileName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) {
            throw new ArgumentException("Output path contains invalid file name characters.", nameof(outputPath));
        }

        return fullPath;
    }

    private static ImportedSource ImportSource(
        byte[] source,
        int sourceIndex,
        int[]? knownPageObjectNumbers,
        int mergedPageOffset,
        IReadOnlyDictionary<int, int>? outputPageIndexByPageObjectNumber,
        PdfLoadOptions? readOptions = null,
        PdfReadDocument? plannedDocument = null,
        PdfDocumentSecurityInfo? sourceSecurity = null,
        PdfPermissionPolicy? sourcePermissionPolicy = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadDocument document;
        if (plannedDocument is null) {
            (_, document) = PdfMutationPlanner.RequireFullRewriteDocument(
                source,
                PdfMutationOperation.MergeDocuments,
                readOptions,
                cancellationToken: cancellationToken);
        } else {
            document = plannedDocument;
        }

        int[] pageObjectNumbers = knownPageObjectNumbers ?? document.Pages.Select(page => page.ObjectNumber).ToArray();
        bool partialPageSelection = pageObjectNumbers.Length != document.Pages.Count;
        Dictionary<int, PdfIndirectObject> objects = partialPageSelection
            ? new Dictionary<int, PdfIndirectObject>(document.Objects)
            : document.Objects;
        string trailerRaw = document.TrailerRaw;
        if (document.Pages.Count == 0) {
            throw new ArgumentException("PDF input " + sourceIndex.ToString(CultureInfo.InvariantCulture) + " does not contain any pages.", nameof(source));
        }

        int formFieldCount = 0;
        int[]? selectedFormFieldRootObjectNumbers = partialPageSelection
            ? PrepareSelectedAcroFormFieldRoots(objects, document, pageObjectNumbers, out formFieldCount)
            : null;
        var copiedPageObjectIds = new HashSet<int>(pageObjectNumbers);
        var catalogState = PdfPageExtractor.PruneCatalogStateForPages(
            objects,
            PdfPageExtractor.ExtractCatalogRewriteState(objects, trailerRaw, cancellationToken),
            copiedPageObjectIds,
            pageObjectNumbers,
            mergedPageOffset,
            outputPageIndexByPageObjectNumber,
            cancellationToken);
        Dictionary<int, Dictionary<string, PdfObject>>? pageOverrides =
            PdfPageExtractor.BuildPageOverridesWithFilteredDestinationLinks(
                objects,
                pageObjectNumbers,
                pageOverrides: null,
                catalogState,
                copiedPageObjectIds,
                cancellationToken);
        var collector = new PdfPageExtractor.ObjectCollector(objects, pageOverrides, undefinedReferencesAreNull: true, cancellationToken: cancellationToken);
        // Validation walked the same pages; a changed page or a selection of pages is walked again.
        if (partialPageSelection || document.ValidatedPageWalk is not { } validated || !collector.TryStartWithPages(validated, pageObjectNumbers)) {
            foreach (int pageObjectNumber in pageObjectNumbers) {
                cancellationToken.ThrowIfCancellationRequested();
                collector.CollectPage(pageObjectNumber);
            }
        }
        // Pages need every object they refer to.
        if (collector.UndefinedObjectNumbers.Count != 0) throw PdfPageExtractor.BuildMissingObjectException(collector.UndefinedObjectNumbers.First());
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
        CollectTaggedMergeObjects(document, collector);
        int[] formFieldRootObjectNumbers;
        if (selectedFormFieldRootObjectNumbers is null) {
            formFieldRootObjectNumbers = CollectAcroFormFieldRoots(objects, document, collector);
            formFieldCount = document.FormFields.Count;
        } else {
            formFieldRootObjectNumbers = selectedFormFieldRootObjectNumbers;
            if (formFieldRootObjectNumbers.Length > 0) {
                CollectAcroFormResources(objects, document, collector);
                foreach (int rootObjectNumber in formFieldRootObjectNumbers) {
                    int generation = objects.TryGetValue(rootObjectNumber, out PdfIndirectObject? rootObject) ? rootObject.Generation : 0;
                    collector.CollectObjectGraph(new PdfReference(rootObjectNumber, generation));
                }
            }
        }
        document.RequireUndefined(source, collector.UndefinedObjectNumbers, cancellationToken);
        return new ImportedSource(
            objects,
            document,
            pageObjectNumbers,
            collector,
            pageOverrides,
            catalogState,
            formFieldRootObjectNumbers,
            formFieldCount,
            sourceSecurity ?? document.Security,
            sourcePermissionPolicy ?? document.ReadOptions.PermissionPolicy) {
            FileVersion = PdfFileAssembler.ResolveFileVersion(PdfSyntax.GetHeaderVersion(source), document.CatalogVersion)
        };
    }

    private static byte[] WriteMerged(
        IReadOnlyList<ImportedSource> sources,
        int primarySourceIndex,
        IReadOnlyList<OutputPageReference>? outputOrder,
        out int outputObjectCount,
        out PdfFileForm form,
        bool importsPages = false,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        GetMergeCollectionCounts(sources, outputOrder, out int retainedObjectCount, out int outputPageCount);
        var objects = new List<PdfSerializedObject>(retainedObjectCount);
        var allPageObjectIds = new List<int>(outputPageCount);
        var plans = new List<SourceWritePlan>(sources.Count);
        int nextObjectId = 1;

        foreach (var source in sources) {
            cancellationToken.ThrowIfCancellationRequested();
            var numberMap = new Dictionary<int, int>(source.Collector.ObjectIds.Count);
            foreach (int sourceId in source.Collector.ObjectIds) {
                cancellationToken.ThrowIfCancellationRequested();
                numberMap[sourceId] = nextObjectId++;
            }

            source.OutputNumberMap = numberMap;
            plans.Add(new SourceWritePlan(source, numberMap));
        }

        if (outputOrder is null) {
            foreach (var plan in plans) {
                cancellationToken.ThrowIfCancellationRequested();
                foreach (int pageObjectNumber in plan.Source.PageObjectNumbers) {
                    cancellationToken.ThrowIfCancellationRequested();
                    allPageObjectIds.Add(plan.NumberMap[pageObjectNumber]);
                }
            }
        } else {
            foreach (var page in outputOrder) {
                cancellationToken.ThrowIfCancellationRequested();
                allPageObjectIds.Add(plans[page.SourceIndex].NumberMap[page.PageObjectNumber]);
            }
        }

        int pagesId = nextObjectId++;
        int catalogId = nextObjectId++;
        int infoId = nextObjectId;

        foreach (var plan in plans) {
            cancellationToken.ThrowIfCancellationRequested();
            var source = plan.Source;
            var context = new PdfPageExtractor.SerializationContext(plan.NumberMap, pagesId, source.Collector.MaterializedPageValues, source.Objects, source.PageOverrides,
                undefinedObjectNumbers: source.Collector.UndefinedObjectNumbers, cancellationToken: cancellationToken);
            foreach (int sourceId in source.Collector.ObjectIds) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!source.Objects.TryGetValue(sourceId, out var sourceObject)) {
                    throw new InvalidOperationException("PDF object " + sourceId.ToString(CultureInfo.InvariantCulture) + " was referenced but not found.");
                }

                int newId = plan.NumberMap[sourceId];
                PdfSerializedObject serializedObject = sourceObject.Value is PdfDictionary dictionary && source.Collector.PageObjectIds.Contains(sourceId)
                    ? PdfPageExtractor.SerializeIndirectPageDictionary(newId, dictionary, sourceId, context)
                    : PdfPageExtractor.SerializeIndirectObjectForAssembly(newId, sourceObject.Value, context);

                objects.Add(serializedObject);
            }
        }

        objects.Add(PdfSerializedObject.FromBytes(PdfObjectBytes.WrapIndirectObjectCancellable(
            pagesId, PdfPageTreeBuilder.BuildPagesDictionaryBytes(allPageObjectIds, cancellationToken), cancellationToken)));
        var primaryPlan = plans[primarySourceIndex];
        var primaryCatalogContext = new PdfPageExtractor.SerializationContext(primaryPlan.NumberMap, pagesId, primaryPlan.Source.Collector.MaterializedPageValues, primaryPlan.Source.Objects,
            undefinedObjectNumbers: primaryPlan.Source.Collector.UndefinedObjectNumbers, cancellationToken: cancellationToken);
        objects.Add(PdfSerializedObject.FromBytes(PdfObjectBytes.WrapIndirectObjectCancellable(
            catalogId, PdfPageExtractor.BuildCatalogDictionaryBytes(pagesId, sources[primarySourceIndex].CatalogState, primaryCatalogContext), cancellationToken)));
        objects.Add(PdfSerializedObject.FromBytes(PdfObjectBytes.WrapIndirectObjectCancellable(
            infoId, PdfPageExtractor.BuildInfoDictionaryBytesCancellable(BuildMergedMetadata(sources, primarySourceIndex, importsPages), cancellationToken), cancellationToken)));

        outputObjectCount = objects.Count;
        PdfFileVersion fileVersion = sources.Max(source => source.FileVersion);
        // The primary source supplies the catalog, so it also decides the file form.
        form = PdfRewriteFileForm.Resolve(sources[primarySourceIndex].Document, fileVersion);
        if (!sources.Any(static source => PdfTaggedPageOrganizer.IsTagged(source.Document)))
            return PdfPageExtractor.Assemble(objects, catalogId, infoId, fileVersion, form, cancellationToken);
        // Combining the structure trees reads this file once and writes it again, so packing its objects would be wasted.
        byte[] merged = PdfPageExtractor.Assemble(objects, catalogId, infoId, fileVersion, PdfFileForm.ClassicTable, cancellationToken);
        return CompleteTaggedMerge(merged, sources, primarySourceIndex, pagesId, catalogId, infoId, fileVersion, form, ref outputObjectCount, cancellationToken);
    }

    private static void GetMergeCollectionCounts(
        IReadOnlyList<ImportedSource> sources,
        IReadOnlyList<OutputPageReference>? outputOrder,
        out int retainedObjectCount,
        out int outputPageCount) {
        long retainedObjects = 3L;
        long pages = outputOrder?.Count ?? 0L;
        for (int index = 0; index < sources.Count; index++) {
            ImportedSource source = sources[index];
            retainedObjects += source.Collector.ObjectIds.Count;
            if (outputOrder is null) pages += source.PageObjectNumbers.Length;
            if (retainedObjects > int.MaxValue || pages > int.MaxValue) {
                throw new InvalidDataException("The merged PDF exceeds the supported in-memory collection limits.");
            }
        }
        retainedObjectCount = (int)retainedObjects;
        outputPageCount = (int)pages;
    }

    private static PdfDocumentProperties BuildMergedMetadata(IReadOnlyList<ImportedSource> sources, int primarySourceIndex, bool importsPages) {
        var primary = sources[primarySourceIndex].Metadata;
        return new PdfDocumentProperties {
            Title = ResolveMergedTitle(sources, primarySourceIndex, importsPages),
            Author = primary.Author,
            Subject = primary.Subject,
            Keywords = primary.Keywords
        };
    }

    /// <summary>The title of the primary document, or of the first document that has one. Pages put into a document do not name it.</summary>
    private static string? ResolveMergedTitle(IReadOnlyList<ImportedSource> sources, int primarySourceIndex, bool importsPages) {
        string? primary = sources[primarySourceIndex].Metadata.Title;
        if (!string.IsNullOrEmpty(primary)) return primary;
        string? later = importsPages ? null : sources.Select(static source => source.Metadata.Title).FirstOrDefault(static title => !string.IsNullOrEmpty(title));
        // Tagged and PDF/UA files need a title; other files stay without one, so viewers show the file name.
        return later ?? (sources.Any(static source => PdfTaggedPageOrganizer.IsTagged(source.Document)) ? "Merged PDF" : null);
    }

    private sealed class ImportedSource {
        public ImportedSource(
            Dictionary<int, PdfIndirectObject> objects,
            PdfReadDocument document,
            int[] pageObjectNumbers,
            PdfPageExtractor.ObjectCollector collector,
            Dictionary<int, Dictionary<string, PdfObject>>? pageOverrides,
            PdfPageExtractor.CatalogRewriteState catalogState,
            int[] formFieldRootObjectNumbers,
            int formFieldCount,
            PdfDocumentSecurityInfo sourceSecurity,
            PdfPermissionPolicy sourcePermissionPolicy) {
            Objects = objects;
            Document = document;
            PageObjectNumbers = pageObjectNumbers;
            var pageNumberByObjectNumber = document.Pages
                .Select((page, index) => new { page.ObjectNumber, PageNumber = index + 1 })
                .ToDictionary(static item => item.ObjectNumber, static item => item.PageNumber);
            SelectedPageNumbers = pageObjectNumbers.Select(pageObjectNumber => pageNumberByObjectNumber[pageObjectNumber]).ToArray();
            var selectedPageNumberSet = new HashSet<int>(SelectedPageNumbers);
            NamedDestinationCount = document.NamedDestinations.Count(destination =>
                destination.PageNumber.HasValue && selectedPageNumberSet.Contains(destination.PageNumber.Value));
            OutlineCount = catalogState.Outlines is null ? 0 : CountOutlines(document.Bookmarks);
            PageLabelCount = CountPageLabelRules(objects, catalogState.PageLabels);
            Collector = collector;
            PageOverrides = pageOverrides;
            CatalogState = catalogState;
            FormFieldRootObjectNumbers = formFieldRootObjectNumbers;
            FormFieldCount = formFieldCount;
            SourceSecurity = sourceSecurity;
            SourcePermissionPolicy = sourcePermissionPolicy;
        }

        public Dictionary<int, PdfIndirectObject> Objects { get; }

        public PdfReadDocument Document { get; }

        public PdfDocumentProperties Metadata => Document.UncheckedMetadata;

        public int[] PageObjectNumbers { get; }

        public int[] SelectedPageNumbers { get; }

        public int NamedDestinationCount { get; }

        public int OutlineCount { get; }

        public int PageLabelCount { get; }

        public PdfPageExtractor.ObjectCollector Collector { get; }

        public Dictionary<int, Dictionary<string, PdfObject>>? PageOverrides { get; }

        public PdfPageExtractor.CatalogRewriteState CatalogState { get; }

        public int[] FormFieldRootObjectNumbers { get; }

        public int FormFieldCount { get; }

        public PdfDocumentSecurityInfo SourceSecurity { get; }

        public PdfPermissionPolicy SourcePermissionPolicy { get; }

        public IReadOnlyDictionary<int, int>? OutputNumberMap { get; set; }

        public PdfFileVersion FileVersion { get; set; }

        private static int CountPageLabelRules(Dictionary<int, PdfIndirectObject> objects, PdfObject? pageLabels) {
            if (PdfObjectLookup.Resolve(objects, pageLabels) is not PdfDictionary dictionary ||
                !dictionary.Items.TryGetValue("Nums", out PdfObject? numsObject) ||
                PdfObjectLookup.Resolve(objects, numsObject) is not PdfArray nums) {
                return 0;
            }

            return nums.Items.Count / 2;
        }
    }

    private sealed class SourceWritePlan {
        public SourceWritePlan(ImportedSource source, Dictionary<int, int> numberMap) {
            Source = source;
            NumberMap = numberMap;
        }

        public ImportedSource Source { get; }

        public Dictionary<int, int> NumberMap { get; }
    }

    private readonly struct OutputPageReference {
        public OutputPageReference(int sourceIndex, int pageObjectNumber) {
            SourceIndex = sourceIndex;
            PageObjectNumber = pageObjectNumber;
        }

        public int SourceIndex { get; }

        public int PageObjectNumber { get; }
    }
}
