namespace OfficeIMO.Pdf;

/// <summary>
/// Helpers for inspecting PDF document metadata and page geometry.
/// </summary>
internal static class PdfInspector {
    private enum ProbeMarker {
        Signatures, Forms, Annotations, Outlines, CatalogView, PageLabels, Names,
        Destinations, OpenActions, ViewerPreferences, TaggedContent, Metadata,
        OutputIntents, EmbeddedFiles, Uri, OptionalContent, ActiveContent
    }

    // One marker catalog serves parsed inspection and the conservative raw fallback.
    private static readonly string[][] ProbeMarkerNames = {
        new[] { "ByteRange", "SigFlags", "Sig" },
        new[] { "AcroForm", "Fields", "FT", "XFA" },
        new[] { "Annots", "Annot" },
        new[] { "Outlines", "UseOutlines" },
        new[] { "PageMode", "PageLayout" },
        new[] { "PageLabels" },
        new[] { "Names" },
        new[] { "Dests" },
        new[] { "OpenAction" },
        new[] { "ViewerPreferences" },
        new[] { "MarkInfo", "StructTreeRoot", "ParentTree", "StructElem" },
        new[] { "Metadata" },
        new[] { "OutputIntents", "OutputIntent" },
        new[] { "EmbeddedFiles", "Filespec", "EmbeddedFile", "AF" },
        new[] { "URI" },
        new[] { "OCProperties", "OCGs", "OCG", "OCMD" },
        PdfActiveContentPolicy.MarkerNames
    };

    private static readonly HashSet<string> ParsedProbeMarkerNames = new HashSet<string>(GetDeferredMarkerNames(), StringComparer.Ordinal);
    private static readonly HashSet<string>[] ReachableProbeMarkerGroups = CreateReachableProbeMarkerGroups();

    /// <summary>Every probe marker name, so deferred objects can record which of them they contain.</summary>
    internal static string[] GetDeferredMarkerNames() {
        var names = new List<string>();
        foreach (string[] group in ProbeMarkerNames) {
            foreach (string name in group) {
                if (!names.Contains(name)) names.Add(name);
            }
        }
        return names.ToArray();
    }

    private static HashSet<string>[] CreateReachableProbeMarkerGroups() {
        var groups = new HashSet<string>[2];
        for (int index = (int)ProbeMarker.OptionalContent; index <= (int)ProbeMarker.ActiveContent; index++) {
            groups[index - (int)ProbeMarker.OptionalContent] =
                new HashSet<string>(ProbeMarkerNames[index], StringComparer.Ordinal);
        }
        return groups;
    }

    /// <summary>
    /// Inspects a PDF from a byte array.
    /// </summary>
    public static PdfDocumentInfo Inspect(byte[] pdf, PdfLoadOptions? options = null) {
        PdfDocumentProbe probe = Probe(pdf, options);
        var document = PdfReadDocument.Open(pdf, options);
        return FromReadDocument(document, probe);
    }

    internal static PdfDocumentInfo Inspect(ReadOnlyMemory<byte> pdf, PdfReadDocument document) =>
        FromReadDocument(document, Probe(pdf, document));

    internal static PdfDocumentInfo Inspect(
        ReadOnlyMemory<byte> pdf,
        PdfReadDocument document,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return FromReadDocument(
            document,
            Probe(pdf, document, cancellationToken),
            pageNumbers: null,
            cancellationToken: cancellationToken);
    }

    internal static PdfDocumentInfo InspectSelectedPages(
        ReadOnlyMemory<byte> pdf,
        PdfReadDocument document,
        int[] pageNumbers,
        CancellationToken cancellationToken) {
        Guard.NotNull(pageNumbers, nameof(pageNumbers));
        cancellationToken.ThrowIfCancellationRequested();
        return FromReadDocument(
            document,
            Probe(pdf, document, cancellationToken),
            pageNumbers,
            includeDocumentWideObjects: true,
            cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Inspects selected source page ranges from a PDF byte array, preserving caller order and overlaps.
    /// </summary>
    public static PdfDocumentInfo InspectPageRanges(byte[] pdf, params PdfPageRange[] pageRanges) {
        return InspectPageRanges(pdf, null, pageRanges);
    }

    /// <summary>
    /// Inspects selected source page ranges from a PDF byte array, preserving caller order and overlaps.
    /// </summary>
    public static PdfDocumentInfo InspectPageRanges(byte[] pdf, PdfLoadOptions? options, params PdfPageRange[] pageRanges) {
        Guard.NotNull(pdf, nameof(pdf));
        PdfDocumentProbe probe = Probe(pdf, options);
        var document = PdfReadDocument.Open(pdf, options);
        int[] pageNumbers = PdfPageRange.ExpandMany(pageRanges, document.Pages.Count, nameof(pageRanges));
        return FromReadDocument(document, probe, pageNumbers);
    }

    /// <summary>
    /// Inspects a PDF from a file path.
    /// </summary>
    public static PdfDocumentInfo Inspect(string path, PdfLoadOptions? options = null) {
        PdfDocumentSource source = PdfDocumentSource.FromPath(path, options);
        return Inspect(source.Bytes, source.Options);
    }

    /// <summary>
    /// Inspects selected source page ranges from a PDF file path, preserving caller order and overlaps.
    /// </summary>
    public static PdfDocumentInfo InspectPageRanges(string path, params PdfPageRange[] pageRanges) {
        return InspectPageRanges(path, null, pageRanges);
    }

    /// <summary>
    /// Inspects selected source page ranges from a PDF file path, preserving caller order and overlaps.
    /// </summary>
    public static PdfDocumentInfo InspectPageRanges(string path, PdfLoadOptions? options, params PdfPageRange[] pageRanges) {
        PdfDocumentSource source = PdfDocumentSource.FromPath(path, options);
        return InspectPageRanges(source.Bytes, source.Options, pageRanges);
    }

    /// <summary>
    /// Inspects a PDF from the current position of a readable stream.
    /// </summary>
    public static PdfDocumentInfo Inspect(Stream stream, PdfLoadOptions? options = null) {
        PdfDocumentSource source = PdfDocumentSource.FromRemainingStream(stream, options);
        return Inspect(source.Bytes, source.Options);
    }

    /// <summary>
    /// Inspects selected source page ranges from the current position of a readable stream, preserving caller order and overlaps.
    /// </summary>
    public static PdfDocumentInfo InspectPageRanges(Stream stream, params PdfPageRange[] pageRanges) {
        return InspectPageRanges(stream, null, pageRanges);
    }

    /// <summary>
    /// Inspects selected source page ranges from the current position of a readable stream, preserving caller order and overlaps.
    /// </summary>
    public static PdfDocumentInfo InspectPageRanges(Stream stream, PdfLoadOptions? options, params PdfPageRange[] pageRanges) {
        PdfDocumentSource source = PdfDocumentSource.FromRemainingStream(stream, options);
        return InspectPageRanges(source.Bytes, source.Options, pageRanges);
    }

    /// <summary>
    /// Reports whether OfficeIMO.Pdf can read or safely rewrite a PDF from a byte array.
    /// </summary>
    public static PdfDocumentPreflight Preflight(byte[] pdf, PdfLoadOptions? options = null) =>
        Preflight(pdf, options, CancellationToken.None);

    internal static PdfDocumentPreflight Preflight(
        byte[] pdf,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(pdf, nameof(pdf));
        return PreflightCore(pdf, options, readDocumentFactory: null, cancellationToken: cancellationToken);
    }

    internal static PdfDocumentPreflight Preflight(
        byte[] pdf,
        PdfLoadOptions options,
        Func<PdfReadDocument> readDocumentFactory) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(readDocumentFactory, nameof(readDocumentFactory));
        return PreflightCore(pdf, options, readDocumentFactory);
    }

    internal static PdfDocumentPreflight Preflight(
        ReadOnlyMemory<byte> pdf,
        PdfLoadOptions options,
        Func<PdfReadDocument>? readDocumentFactory,
        CancellationToken cancellationToken) =>
        PreflightCore(pdf, options, readDocumentFactory, cancellationToken: cancellationToken);

    /// <summary>
    /// Proves the structural contract required to transfer unchanged pages between PDFs.
    /// Page content bytes are preserved verbatim, so this path does not inflate them merely
    /// to prove capabilities that extraction and merge do not consume.
    /// </summary>
    internal static PdfDocumentPreflight PreflightPageTransfer(
        byte[] pdf,
        PdfLoadOptions options,
        Func<PdfReadDocument> readDocumentFactory,
        CancellationToken cancellationToken) {
        Guard.NotNull(readDocumentFactory, nameof(readDocumentFactory));
        return PreflightCore(
            pdf,
            options,
            readDocumentFactory,
            validatePageContentStreams: false,
            cancellationToken);
    }

    private static PdfDocumentPreflight PreflightCore(
        ReadOnlyMemory<byte> pdf,
        PdfLoadOptions? options,
        Func<PdfReadDocument>? readDocumentFactory,
        bool validatePageContentStreams = true,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        PdfReadDocument? readDocument = null;
        Exception? readDocumentException = null;
        PdfDocumentProbe probe;
        bool probeFromReadDocument = false;
        try {
            readDocument = readDocumentFactory is null
                ? PdfReadDocument.Open(pdf, effectiveOptions, cancellationToken)
                : readDocumentFactory();
            probe = Probe(pdf, readDocument, cancellationToken);
            probeFromReadDocument = true;
        } catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException && ex is not StackOverflowException) {
            readDocumentException = ex;
            probe = Probe(pdf, effectiveOptions, captureEncryptionFailure: true, cancellationToken);
        }

        var diagnostics = new List<string>();
        var readBlockers = new List<PdfReadBlocker>();
        var rewriteBlockers = new List<PdfRewriteBlocker>();
        PdfDocumentInfo? info = null;

        if (probe.HeaderVersion is null) {
            AddReadBlocker(PdfReadBlockerKind.MissingHeader, "PDF header was not found.");
        }

        if (probe.HasEncryption) {
            AddRewriteBlocker(PdfRewriteBlockerKind.Encryption, "Encrypted input requires operation-specific planning. Authenticated unsigned PDFs support proven page, metadata, sanitization, and simple form rewrites when the required permissions are authorized; security changes require owner authorization.");
        }

        bool canRead = readBlockers.Count == 0;
        if (canRead) {
            try {
                if (readDocumentException is not null) {
                    throw readDocumentException;
                }

                readDocument ??= PdfReadDocument.Open(pdf, effectiveOptions, cancellationToken);
                if (!probeFromReadDocument) {
                    probe = Probe(pdf, readDocument, cancellationToken);
                }
                // Moving unchanged pages needs each page checked, not the links and annotations of all pages kept together.
                info = FromReadDocument(readDocument, probe, keepPages: validatePageContentStreams, cancellationToken: cancellationToken);
                if (info.PageCount == 0) {
                    AddReadBlocker(PdfReadBlockerKind.NoPages, "No PDF pages were discovered.");
                    canRead = false;
                }

                if (validatePageContentStreams) {
                    try {
                        var unsupportedContentFilters = GetUnsupportedContentStreamFilters(readDocument, cancellationToken);
                        if (unsupportedContentFilters.Count > 0) {
                            if (ContainsFilter(unsupportedContentFilters, "Crypt")) {
                                AddReadBlocker(
                                    PdfReadBlockerKind.ContextDependentContentStreamFilter,
                                    "PDF page content streams use the context-dependent Crypt filter and cannot be transferred safely.");
                                unsupportedContentFilters.Remove("Crypt");
                            }

                            if (unsupportedContentFilters.Count > 0) {
                                AddReadBlocker(
                                    PdfReadBlockerKind.UnsupportedContentStreamFilter,
                                    "PDF page content streams use unsupported filter(s): " + string.Join(", ", unsupportedContentFilters) + ".");
                            }
                            canRead = false;
                        }
                    } catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException && ex is not StackOverflowException) {
                        AddReadBlocker(
                            PdfReadBlockerKind.ContentStreamDecodeFailure,
                            "PDF page content streams could not be decoded by OfficeIMO.Pdf: " + ex.Message);
                        canRead = false;
                    }
                }

                if (!HasReadBlocker(PdfReadBlockerKind.ContextDependentContentStreamFilter) &&
                    HasContextDependentTransferFilter(readDocument, cancellationToken)) {
                    AddReadBlocker(
                        PdfReadBlockerKind.ContextDependentContentStreamFilter,
                        "PDF page-related streams use the context-dependent Crypt filter and cannot be transferred safely.");
                    canRead = false;
                }
            } catch (OfficePasswordException ex) {
                readDocumentException ??= ex;
                AddReadBlocker(PdfReadBlockerKind.Encryption, ex.Message);
                canRead = false;
            } catch (PdfUnsupportedEncryptionException ex) {
                readDocumentException ??= ex;
                AddReadBlocker(PdfReadBlockerKind.Encryption, ex.Message);
                canRead = false;
            } catch (Exception ex) when (ex is not OperationCanceledException && ex is not OutOfMemoryException && ex is not StackOverflowException) {
                readDocumentException ??= ex;
                AddReadBlocker(PdfReadBlockerKind.ParserUnsupported, "PDF could not be parsed by OfficeIMO.Pdf: " + ex.Message);
                canRead = false;
            }
        }

        if (readDocument?.RepairReport.HasUnreadableObjects == true)
            AddRewriteBlocker(PdfRewriteBlockerKind.IncompleteObjectGraph,
                "PDF contains unreadable indirect objects; mutation cannot prove preservation or signature safety.");

        if (readDocument is not null && info is not null && info.PageCount > 0 && !probe.HasEncryption) {
            cancellationToken.ThrowIfCancellationRequested();
            string? graphFailure = readDocument.GetRewriteObjectGraphFailure(ValidateRewriteObjectGraph, cancellationToken);
            if (graphFailure is not null) {
                AddRewriteBlocker(PdfRewriteBlockerKind.InvalidObjectReferences, graphFailure);
            }
        }

        if (probe.HasSignatures) {
            AddRewriteBlocker(PdfRewriteBlockerKind.Signatures, "Signed PDF files are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasForms) {
            AddRewriteBlocker(PdfRewriteBlockerKind.Forms, "PDF contains AcroForm fields; this writer requires explicit field and widget preservation.");
        }

        var rewriteMarkerSource = new PdfRewriteMarkerSource(pdf, effectiveOptions, readDocument);

        if (probe.HasBookmarks && (readDocument is null || PdfSyntax.HasUnsupportedOutlineRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.Outlines, "PDF outlines are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasPageLabels && (readDocument is null || PdfSyntax.HasUnsupportedPageLabelRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.PageLabels, "PDF page labels are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasCatalogNameTrees && (readDocument is null || PdfSyntax.HasUnsupportedCatalogNameTreeRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.CatalogNameTrees, "PDF catalog name trees are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasNamedDestinations && (readDocument is null || PdfSyntax.HasUnsupportedNamedDestinationRewriteMarkers(rewriteMarkerSource, effectiveOptions.Limits, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.NamedDestinations, "PDF named destinations are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasOpenActions && (readDocument is null || PdfSyntax.HasUnsupportedOpenActionRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.OpenActions, "PDF open actions are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasViewerPreferences && (readDocument is null || PdfSyntax.HasUnsupportedViewerPreferenceRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.ViewerPreferences, "PDF viewer preferences are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasTaggedContent) {
            AddRewriteBlocker(PdfRewriteBlockerKind.TaggedContent, "PDF tagged content structure is not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasXmpMetadata && (readDocument is null || PdfSyntax.HasUnsupportedXmpMetadataRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.XmpMetadata, "PDF XMP metadata is not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasCatalogUri && (readDocument is null || PdfSyntax.HasUnsupportedCatalogUriRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.CatalogUri, "PDF catalog URI dictionaries are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasOutputIntents && (readDocument is null || PdfSyntax.HasUnsupportedOutputIntentRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.OutputIntents, "PDF output intents are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasEmbeddedFiles && (readDocument is null || PdfSyntax.HasUnsupportedEmbeddedFileRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.EmbeddedFiles, "PDF embedded files are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasOptionalContent && (readDocument is null || PdfSyntax.HasUnsupportedOptionalContentRewriteMarkers(rewriteMarkerSource, cancellationToken))) {
            AddRewriteBlocker(PdfRewriteBlockerKind.OptionalContent, "PDF optional content layers are not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        if (probe.HasActiveContent) {
            AddRewriteBlocker(PdfRewriteBlockerKind.ActiveContent, "PDF active content is not supported for rewriting by OfficeIMO.Pdf yet.");
        }

        cancellationToken.ThrowIfCancellationRequested();
        bool canRewrite = canRead && rewriteBlockers.Count == 0;
        return new PdfDocumentPreflight(probe, info, canRead, canRewrite, diagnostics.AsReadOnly(), readBlockers.AsReadOnly(), rewriteBlockers.AsReadOnly(), effectiveOptions.PermissionPolicy, readDocumentException) {
            CompressedRedactionStructuresProof = new Lazy<bool>(() => readDocument is not null &&
                PdfSyntax.HasCompressedRedactionStructures(readDocument), LazyThreadSafetyMode.PublicationOnly),
            // A plan keeps its preflight beyond this call, so the proofs own no caller token and never cache a failure.
            RedactionNavigationProof = new Lazy<bool>(() => readDocument is not null &&
                PdfRedactionNavigation.CanPreserve(readDocument, CancellationToken.None), LazyThreadSafetyMode.PublicationOnly),
            XmpMetadataAppendProof = proofCancellation => readDocument is not null && info is not null &&
                PdfIncrementalUpdater.CanPreserveXmpMetadataAppendOnly(rewriteMarkerSource.Parse(proofCancellation).Map,
                    readDocument.Security, info.XmpMetadata),
            RedactionObjectGraphProof = new Lazy<bool>(() => readDocument is not null &&
                PdfSyntax.CanNormalizeRedactionObjectGraph(pdf, readDocument, CancellationToken.None), LazyThreadSafetyMode.PublicationOnly),
            CatalogPreservingExtractionGraphFailure = new Lazy<string?>(() =>
                readDocument is not null && PdfPageExtractor.UsesCatalogPreservingWriter(readDocument, rewriteBlockers)
                    ? PdfPageExtractor.FindCatalogObjectGraphFailure(pdf, readDocument, CancellationToken.None)
                    : null, LazyThreadSafetyMode.PublicationOnly)
        };

        void AddReadBlocker(PdfReadBlockerKind kind, string message) {
            AddDiagnostic(message);
            readBlockers.Add(new PdfReadBlocker(kind, message));
        }

        bool HasReadBlocker(PdfReadBlockerKind kind) {
            for (int i = 0; i < readBlockers.Count; i++) {
                if (readBlockers[i].Kind == kind) return true;
            }

            return false;
        }

        void AddRewriteBlocker(PdfRewriteBlockerKind kind, string message) {
            AddDiagnostic(message);
            rewriteBlockers.Add(new PdfRewriteBlocker(kind, message));
        }

        void AddDiagnostic(string message) {
            if (!diagnostics.Contains(message)) {
                diagnostics.Add(message);
            }
        }
    }

    private static string? ValidateRewriteObjectGraph(
        PdfReadDocument document,
        CancellationToken cancellationToken) {
        try {
            CollectRewriteObjectGraph(document, cancellationToken);
            return null;
        } catch (Exception ex) when (ex is OfficeLimitExceededException or InvalidOperationException || ex is NotSupportedException || ex is ArgumentException) {
            return "PDF object graph is not safe for rewriting by OfficeIMO.Pdf yet: " + ex.Message;
        }
    }

    private static void CollectRewriteObjectGraph(
        PdfReadDocument document,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Dictionary<int, PdfIndirectObject> objects = document.Objects;
        var catalogState = document.GetCatalogRewriteState(cancellationToken);
        var collector = new PdfPageExtractor.ObjectCollector(objects, cancellationToken: cancellationToken);

        var pageObjectNumbers = new int[document.Pages.Count];
        for (int i = 0; i < pageObjectNumbers.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            pageObjectNumbers[i] = document.Pages[i].ObjectNumber;
            collector.CollectPage(pageObjectNumbers[i]);
        }
        document.ValidatedPageWalk = collector.CapturePages(pageObjectNumbers);

        collector.CollectObjectGraph(catalogState.Outlines);
        collector.CollectObjectGraph(catalogState.PageLabels);
        collector.CollectObjectGraph(catalogState.NamedDestinationNameTree);
        collector.CollectObjectGraph(catalogState.XmpMetadata);
        collector.CollectObjectGraph(catalogState.CatalogUri);
        collector.CollectObjectGraph(catalogState.OutputIntents);
        collector.CollectObjectGraph(catalogState.EmbeddedFiles);
        collector.CollectObjectGraph(catalogState.AssociatedFiles);
        collector.CollectObjectGraph(catalogState.OptionalContent);
    }

    /// <summary>
    /// Reports whether OfficeIMO.Pdf can read or safely rewrite a PDF from a file path.
    /// </summary>
    public static PdfDocumentPreflight Preflight(string path, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        PdfDocumentSource source = PdfDocumentSource.FromPath(path, options);
        return Preflight(source.Bytes, source.Options);
    }

    /// <summary>
    /// Reports whether OfficeIMO.Pdf can read or safely rewrite a PDF from the current position of a readable stream.
    /// </summary>
    public static PdfDocumentPreflight Preflight(Stream stream, PdfLoadOptions? options = null) {
        PdfDocumentSource source = PdfDocumentSource.FromRemainingStream(stream, options);
        return Preflight(source.Bytes, source.Options);
    }

    private static List<string> GetUnsupportedContentStreamFilters(
        PdfReadDocument document,
        CancellationToken cancellationToken) {
        var unsupported = new List<string>();
        for (int i = 0; i < document.Pages.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (string filterName in document.Pages[i].GetUnsupportedContentStreamFilters(cancellationToken)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!ContainsFilter(unsupported, filterName)) {
                    unsupported.Add(filterName);
                }
            }
        }

        return unsupported;
    }

    private static bool HasContextDependentTransferFilter(
        PdfReadDocument document,
        CancellationToken cancellationToken) {
        foreach (PdfIndirectObject indirectObject in document.Objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            // Values that are not built yet are dictionaries or object-stream members, never streams.
            if (indirectObject.TryGetUnbuiltSummary(out _)) continue;
            if (indirectObject.Value is PdfStream stream &&
                Filters.StreamDecoder.HasDeclaredFilter(stream.Dictionary, "Crypt", document.Objects)) {
                return true;
            }
        }

        return false;
    }

    private static bool ContainsFilter(List<string> filters, string filterName) {
        for (int i = 0; i < filters.Count; i++) {
            if (string.Equals(filters[i], filterName, StringComparison.Ordinal)) {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Reads lightweight PDF markers from a byte array without full document parsing.
    /// </summary>
    public static PdfDocumentProbe Probe(byte[] pdf, PdfLoadOptions? options = null) {
        return Probe(pdf, options, CancellationToken.None);
    }

    internal static PdfDocumentProbe Probe(
        byte[] pdf,
        PdfLoadOptions? options,
        CancellationToken cancellationToken,
        bool captureEncryptionFailure = false) {
        Guard.NotNull(pdf, nameof(pdf));
        return Probe((ReadOnlyMemory<byte>)pdf, options, captureEncryptionFailure, cancellationToken);
    }

    private static PdfDocumentProbe Probe(
        ReadOnlyMemory<byte> pdf,
        PdfLoadOptions? options,
        bool captureEncryptionFailure,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();

        PdfDocumentSecurityInfo security = PdfSyntax.ReadDocumentSecurityInfo(
            pdf,
            options,
            includeParsedDetails: true,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        try {
            var (objects, trailerRaw) = PdfSyntax.ParseObjects(pdf, options, out PdfRepairReport repairReport, out _, cancellationToken);
            return Probe(pdf, security, objects, trailerRaw, repairReport, cancellationToken);
        } catch (Exception ex) when (
            ex is not PdfEncryptionException &&
            ex is not OfficePasswordException &&
            ex is not OperationCanceledException &&
            ex is not OutOfMemoryException &&
            ex is not StackOverflowException) {
            cancellationToken.ThrowIfCancellationRequested();
            return ProbeFromRawBytes(pdf, security, cancellationToken);
        } catch (Exception ex) when (ex is PdfEncryptionException or OfficePasswordException && (options?.Password is null || captureEncryptionFailure)) {
            cancellationToken.ThrowIfCancellationRequested();
            // Preflight retains the authentication failure as a blocker; an explicit probe still throws for a wrong password.
            return ProbeFromRawBytes(pdf, security, cancellationToken);
        }
    }

    internal static PdfDocumentProbe Probe(ReadOnlyMemory<byte> pdf, PdfReadDocument document) =>
        Probe(pdf, document.Security, document.Objects, document.TrailerRaw, document.RepairReport);

    internal static PdfDocumentProbe Probe(
        ReadOnlyMemory<byte> pdf,
        PdfReadDocument document,
        CancellationToken cancellationToken) =>
        Probe(pdf, document.Security, document.Objects, document.TrailerRaw, document.RepairReport, cancellationToken);

    private static PdfDocumentProbe Probe(
        ReadOnlyMemory<byte> pdf,
        PdfDocumentSecurityInfo security,
        Dictionary<int, PdfIndirectObject> objects,
        string trailerRaw,
        PdfRepairReport repairReport,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDictionary? catalog = PdfSyntax.FindCatalog(objects, trailerRaw, cancellationToken);
        // A single parsed walk replaces a separate full graph scan for every feature.
        HashSet<string> presentNames = PdfSyntax.CollectParsedPdfNames(objects, ParsedProbeMarkerNames, cancellationToken);
        // A name found nowhere in the file cannot be reachable from its catalog, which spares ordinary files the graph walk.
        int reachableMarkerGroups = catalog is null || !Array.Exists(ReachableProbeMarkerGroups, presentNames.Overlaps)
            ? 0
            : PdfSyntax.MatchReachableParsedPdfNameGroups(
                catalog,
                objects,
                ReachableProbeMarkerGroups,
                cancellationToken);
        bool rawFallback = repairReport.HasIncompleteObjectCoverage;
        bool Has(ProbeMarker marker) {
            cancellationToken.ThrowIfCancellationRequested();
            // Parsed dictionaries are authoritative here. Stream bytes and string values
            // can contain marker-shaped text, including random encrypted payload bytes.
            string[] names = ProbeMarkerNames[(int)marker];
            foreach (string name in names) {
                if (presentNames.Contains(name)) return true;
            }
            bool found = rawFallback && PdfSyntax.ContainsAnyPdfName(pdf, cancellationToken, names);
            cancellationToken.ThrowIfCancellationRequested();
            return found;
        }
        bool HasReachable(ProbeMarker marker) {
            cancellationToken.ThrowIfCancellationRequested();
            int markerIndex = (int)marker - (int)ProbeMarker.OptionalContent;
            return (reachableMarkerGroups & (1 << markerIndex)) != 0;
        }

        return new PdfDocumentProbe(
            PdfSyntax.GetHeaderVersion(pdf.Span),
            security.HasEncryption,
            Has(ProbeMarker.Signatures),
            Has(ProbeMarker.Forms),
            Has(ProbeMarker.Annotations),
            Has(ProbeMarker.Outlines),
            Has(ProbeMarker.CatalogView),
            Has(ProbeMarker.PageLabels),
            Has(ProbeMarker.Names),
            Has(ProbeMarker.Destinations),
            Has(ProbeMarker.OpenActions),
            Has(ProbeMarker.ViewerPreferences),
            Has(ProbeMarker.TaggedContent),
            Has(ProbeMarker.Metadata),
            catalog?.Items.ContainsKey("URI") == true,
            Has(ProbeMarker.OutputIntents),
            Has(ProbeMarker.EmbeddedFiles),
            HasReachable(ProbeMarker.OptionalContent),
            HasReachable(ProbeMarker.ActiveContent),
            security);
    }

    private static PdfDocumentProbe ProbeFromRawBytes(
        ReadOnlyMemory<byte> pdf,
        PdfDocumentSecurityInfo security,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        bool Has(ProbeMarker marker) => PdfSyntax.ContainsAnyPdfName(pdf, cancellationToken, ProbeMarkerNames[(int)marker]);

        return new PdfDocumentProbe(
            PdfSyntax.GetHeaderVersion(pdf.Span),
            security.HasEncryption,
            Has(ProbeMarker.Signatures),
            Has(ProbeMarker.Forms),
            Has(ProbeMarker.Annotations),
            Has(ProbeMarker.Outlines),
            Has(ProbeMarker.CatalogView),
            Has(ProbeMarker.PageLabels),
            Has(ProbeMarker.Names),
            Has(ProbeMarker.Destinations),
            Has(ProbeMarker.OpenActions),
            Has(ProbeMarker.ViewerPreferences),
            Has(ProbeMarker.TaggedContent),
            Has(ProbeMarker.Metadata),
            Has(ProbeMarker.Uri),
            Has(ProbeMarker.OutputIntents),
            Has(ProbeMarker.EmbeddedFiles),
            Has(ProbeMarker.OptionalContent),
            Has(ProbeMarker.ActiveContent),
            security);
    }

    /// <summary>
    /// Reads lightweight PDF markers from a file path without full document parsing.
    /// </summary>
    public static PdfDocumentProbe Probe(string path, PdfLoadOptions? options = null) {
        PdfDocumentSource source = PdfDocumentSource.FromPath(path, options);
        return Probe(source.Bytes, source.Options);
    }

    /// <summary>
    /// Reads lightweight PDF markers from the current position of a readable stream without full document parsing.
    /// </summary>
    public static PdfDocumentProbe Probe(Stream stream, PdfLoadOptions? options = null) {
        PdfDocumentSource source = PdfDocumentSource.FromRemainingStream(stream, options);
        return Probe(source.Bytes, source.Options);
    }

    internal static PdfDocumentInfo FromReadDocument(
        PdfReadDocument document,
        PdfDocumentProbe probe,
        int[]? pageNumbers = null,
        bool includeDocumentWideObjects = false,
        bool keepPages = true,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        pageNumbers ??= PdfPageRangeObjectFilter.GetAllPageNumbers(document.Pages.Count);
        bool useDocumentWideObjects = includeDocumentWideObjects ||
            PdfPageRangeObjectFilter.ShouldUseDocumentWideObjects(document.Pages.Count, pageNumbers);
        IReadOnlyList<PdfFormField> formFields = useDocumentWideObjects
            ? document.UncheckedFormFields
            : PdfPageRangeObjectFilter.FilterFormFieldsByPageNumbers(document.UncheckedFormFields, pageNumbers, preservePageDuplicates: true);
        IReadOnlyList<PdfBookmarkItem> outlines = useDocumentWideObjects
            ? document.UncheckedOutlines
            : PdfPageRangeObjectFilter.FilterOutlinesByPageNumbers(document.UncheckedOutlines, pageNumbers);
        IReadOnlyList<PdfPageLabel> pageLabels = useDocumentWideObjects
            ? document.UncheckedPageLabels
            : PdfPageRangeObjectFilter.FilterPageLabelsByPageNumbers(document.UncheckedPageLabels, pageNumbers);
        IReadOnlyList<PdfNamedDestination> namedDestinations = useDocumentWideObjects
            ? document.UncheckedNamedDestinations
            : PdfPageRangeObjectFilter.FilterNamedDestinationsByPageNumbers(document.UncheckedNamedDestinations, pageNumbers);
        IReadOnlyList<PdfCatalogAction> catalogActions = useDocumentWideObjects
            ? document.UncheckedCatalogActions
            : Array.Empty<PdfCatalogAction>();
        IReadOnlyList<PdfAttachmentInfo> attachments = useDocumentWideObjects
            ? document.UncheckedAttachments
            : Array.Empty<PdfAttachmentInfo>();
        IReadOnlyList<PdfOutputIntentInfo> outputIntents = useDocumentWideObjects
            ? document.GetReportOutputIntents(cancellationToken)
            : Array.Empty<PdfOutputIntentInfo>();
        bool outputIntentsAreComplete = useDocumentWideObjects && document.UncheckedOutputIntentsAreComplete;
        PdfXmpMetadataInfo? xmpMetadata = useDocumentWideObjects
            ? document.UncheckedXmpMetadata
            : null;
        PdfTaggedContentInfo? taggedContent = useDocumentWideObjects
            ? document.UncheckedTaggedContent
            : null;
        PdfOptionalContentProperties? optionalContent = useDocumentWideObjects
            ? document.UncheckedOptionalContent
            : null;
        PdfDocumentOpenAction? openAction = useDocumentWideObjects
            ? document.UncheckedOpenAction
            : PdfPageRangeObjectFilter.FilterOpenActionByPageNumbers(document.UncheckedOpenAction, pageNumbers);

        cancellationToken.ThrowIfCancellationRequested();
        List<PdfPageInfo>? pages = keepPages ? new List<PdfPageInfo>(pageNumbers.Length) : null;
        var widgetsByPage = BuildFormWidgetsByPage(document.UncheckedFormFields, cancellationToken);
        for (int i = 0; i < pageNumbers.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfPageInfo page = ReadPageInfo(document, pageNumbers[i], widgetsByPage, cancellationToken);
            pages?.Add(page);
        }

        IReadOnlyList<PdfPageInfo> pageList = pages is null ? new PagesReadOnDemand(document, pageNumbers, widgetsByPage) : pages.AsReadOnly();
        return new PdfDocumentInfo(pageList, document.UncheckedMetadata, outlines, pageLabels, namedDestinations, catalogActions, attachments, outputIntents, outputIntentsAreComplete, xmpMetadata, taggedContent, optionalContent, openAction, document.ViewerPreferences, formFields, document.UncheckedAcroFormDefaultAppearance, document.UncheckedAcroFormQuadding, document.UncheckedAcroFormXfa, document.UncheckedAcroFormNeedAppearances, document.UncheckedAcroFormSignatureFlags, document.Security, probe.HeaderVersion, document.CatalogPageMode, document.CatalogPageLayout, document.CatalogVersion, document.CatalogLanguage, document.Security.HasSignatures || probe.HasSignatures, probe.HasForms || document.UncheckedAcroFormXfa is not null, probe.HasAnnotations, probe.HasBookmarks, probe.HasCatalogViewSettings, probe.HasPageLabels, probe.HasCatalogNameTrees, probe.HasNamedDestinations, probe.HasOpenActions, probe.HasViewerPreferences, probe.HasTaggedContent, probe.HasXmpMetadata, probe.HasCatalogUri, probe.HasOutputIntents, probe.HasEmbeddedFiles, probe.HasOptionalContent, probe.HasActiveContent, useDocumentWideObjects && document.HasOnlyFormOwnedActiveContent(), useDocumentWideObjects ? document.UncheckedPortfolio : null);
    }

    /// <summary>Pages that were checked but not kept, read again when a caller asks for one.</summary>
    private sealed class PagesReadOnDemand(PdfReadDocument document, int[] pageNumbers,
        Dictionary<int, IReadOnlyList<PdfFormWidget>> widgetsByPage) : IReadOnlyList<PdfPageInfo> {
        public int Count => pageNumbers.Length;

        public PdfPageInfo this[int index] => ReadPageInfo(document, pageNumbers[index], widgetsByPage, CancellationToken.None);

        public IEnumerator<PdfPageInfo> GetEnumerator() {
            for (int i = 0; i < Count; i++) yield return this[i];
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }

    /// <summary>One page of an opened document, without inspecting the rest of it.</summary>
    internal static PdfPageInfo ReadPageInfo(PdfReadDocument document, int pageNumber, CancellationToken cancellationToken) =>
        ReadPageInfo(document, pageNumber, BuildFormWidgetsByPage(document.UncheckedFormFields, cancellationToken), cancellationToken);

    private static PdfPageInfo ReadPageInfo(PdfReadDocument document, int pageNumber,
        Dictionary<int, IReadOnlyList<PdfFormWidget>> widgetsByPage, CancellationToken cancellationToken) {
        PdfReadPage page = document.Pages[pageNumber - 1];
        PdfPageGeometry geometry = page.GetGeometry();
        var (width, height) = PdfReadPage.GetPageSize(geometry);
        int rotation = page.RotationDegrees;
        var pageLinks = page.GetLinkAnnotationsUnchecked(cancellationToken);
        for (int j = 0; j < pageLinks.Count; j++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLinkAnnotation link = pageLinks[j];
            link.SetPageNumbers(pageNumber, link.DestinationPageObjectNumber is int destination
                ? document.GetPageNumberForObject(destination, cancellationToken) : link.DestinationPageNumber);
        }

        var pageAnnotations = page.GetAnnotationsUnchecked(cancellationToken);
        for (int j = 0; j < pageAnnotations.Count; j++) {
            cancellationToken.ThrowIfCancellationRequested();
            pageAnnotations[j].SetPageNumber(pageNumber);
        }

        var pageActions = page.GetPageActionsUnchecked(cancellationToken);
        var actions = new List<PdfPageAction>(pageActions.Count);
        for (int j = 0; j < pageActions.Count; j++) {
            cancellationToken.ThrowIfCancellationRequested();
            actions.Add(pageActions[j].WithPageNumber(pageNumber));
        }

        widgetsByPage.TryGetValue(pageNumber, out IReadOnlyList<PdfFormWidget>? formWidgets);
        return new PdfPageInfo(pageNumber, width, height, rotation, geometry, pageLinks, formWidgets, pageAnnotations, actions);
    }

    private static Dictionary<int, IReadOnlyList<PdfFormWidget>> BuildFormWidgetsByPage(
        IReadOnlyList<PdfFormField> fields,
        CancellationToken cancellationToken = default) {
        var grouped = new Dictionary<int, List<PdfFormWidget>>();
        for (int i = 0; i < fields.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<PdfFormWidget> widgets = fields[i].Widgets;
            for (int j = 0; j < widgets.Count; j++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfFormWidget widget = widgets[j];
                if (!widget.PageNumber.HasValue) {
                    continue;
                }

                if (!grouped.TryGetValue(widget.PageNumber.Value, out List<PdfFormWidget>? pageWidgets)) {
                    pageWidgets = new List<PdfFormWidget>();
                    grouped.Add(widget.PageNumber.Value, pageWidgets);
                }

                pageWidgets.Add(widget);
            }
        }

        var result = new Dictionary<int, IReadOnlyList<PdfFormWidget>>();
        foreach (var item in grouped) {
            result.Add(item.Key, item.Value.AsReadOnly());
        }

        return result;
    }
}
