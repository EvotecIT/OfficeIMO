#pragma warning disable RS0026 // Existing optional-parameter overload families keep their shape.

namespace OfficeIMO.Pdf;

[PowerForge.Fluent.Fluent]
public sealed partial class PdfDocument {
    /// <summary>
    /// Reports read and rewrite capabilities for a PDF byte array without requiring the document to open successfully.
    /// This is useful for encrypted, malformed, or otherwise unsupported input that still needs a diagnostic report.
    /// </summary>
    internal static PdfDocumentPreflight Preflight(byte[] pdf, PdfLoadOptions? options = null) =>
        PdfInspector.Preflight(pdf, options);

    /// <summary>
    /// Reports read and rewrite capabilities for a PDF byte array with cooperative cancellation.
    /// </summary>
    internal static PdfDocumentPreflight Preflight(
        byte[] pdf,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) =>
        PdfInspector.Preflight(pdf, options, cancellationToken);

    /// <summary>
    /// Reports read and rewrite capabilities for a PDF file without requiring the document to open successfully.
    /// This is useful for encrypted, malformed, or otherwise unsupported input that still needs a diagnostic report.
    /// </summary>
    internal static PdfDocumentPreflight Preflight(string path, PdfLoadOptions? options = null) =>
        PdfInspector.Preflight(path, options);

    /// <summary>
    /// Reports read and rewrite capabilities for a readable PDF stream without requiring the document to open successfully.
    /// The stream is consumed from its current position.
    /// </summary>
    internal static PdfDocumentPreflight Preflight(Stream stream, PdfLoadOptions? options = null) =>
        PdfInspector.Preflight(stream, options);

    /// <summary>
    /// Produces one consolidated health and capability report.
    /// Supply a compliance profile to include artifact readback readiness.
    /// </summary>
    public PdfAnalysisReport Analyze(PdfComplianceProfile complianceProfile = PdfComplianceProfile.None, CancellationToken cancellationToken = default) {
        var snapshot = GetReportSnapshot(options: null, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        snapshot.Document.DemandContentExtraction("analysis report");
        PdfDocumentInfo info = PdfInspector.Inspect(snapshot.Bytes, snapshot.Document, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = PdfDocumentSource.GetWholeArrayOrCopy(snapshot.Bytes);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(
            bytes,
            snapshot.Options,
            () => snapshot.Document,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDiagnosticReport diagnostics = PdfDiagnostics.Analyze(
            bytes,
            snapshot.Document,
            info,
            preflight,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOptimizationReport optimization = PdfDiagnostics.BuildOptimizationReport(diagnostics, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfSignatureValidationReport signatures = PdfSignatureValidator.Validate(
            bytes,
            info.Security,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfAppendOnlyMutationReport appendOnlyMutation = PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(info.Security);
        PdfComplianceReadinessReport? compliance = complianceProfile == PdfComplianceProfile.None
            ? null
            : PdfComplianceAnalyzer.AssessReadback(
                complianceProfile,
                snapshot.Document,
                info,
                cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();

        return new PdfAnalysisReport(
            info,
            preflight,
            diagnostics,
            optimization,
            signatures,
            appendOnlyMutation,
            snapshot.Document.RepairReport,
            compliance);
    }

    /// <summary>
    /// Inspects metadata, pages, annotations, fields, and catalog-level state.
    /// </summary>
    public PdfDocumentInfo Inspect(CancellationToken cancellationToken = default) => Inspect(ReadOptions, cancellationToken);

    internal PdfDocumentInfo Inspect(PdfLoadOptions? options, CancellationToken cancellationToken = default) {
        var snapshot = GetReadSnapshot(options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        snapshot.Document.DemandContentExtraction("logical object");
        return PdfInspector.Inspect(snapshot.InspectionBytes, snapshot.Document, cancellationToken);
    }

    internal PdfDocumentInfo InspectSelectedPages(IReadOnlyList<int> pageNumbers, CancellationToken cancellationToken) {
        Guard.NotNull(pageNumbers, nameof(pageNumbers));
        var snapshot = GetReadSnapshot(ReadOptions, cancellationToken);
        snapshot.Document.DemandContentExtraction("logical object");
        return PdfInspector.InspectSelectedPages(snapshot.InspectionBytes, snapshot.Document, pageNumbers.ToArray(), cancellationToken);
    }

    /// <summary>
    /// Reports read and rewrite capabilities for this PDF.
    /// </summary>
    internal PdfDocumentPreflight Preflight(PdfLoadOptions? options = null) =>
        GetPreflightSnapshot(options, CancellationToken.None).Preflight;

    /// <summary>Reports read and rewrite capabilities with cooperative cancellation.</summary>
    internal PdfDocumentPreflight Preflight(PdfLoadOptions? options, CancellationToken cancellationToken) =>
        GetPreflightSnapshot(options, cancellationToken).Preflight;

    /// <summary>Captures one byte snapshot while keeping parser failures inside diagnostic preflight.</summary>
    private (ReadOnlyMemory<byte> Bytes, PdfLoadOptions Options, PdfDocumentPreflight Preflight) GetPreflightSnapshot(
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentSource? source = _source?.DetachBorrowed(cancellationToken);
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options ?? source?.Options ?? ReadOptions);
        ReadOnlyMemory<byte> bytes = source is null
            ? GetBytesForOperation(cancellationToken)
            : source.GetMemory(cancellationToken);
        Func<PdfReadDocument>? readDocumentFactory = source is null
            ? null
            : () => source.Read(effectiveOptions, cancellationToken);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(bytes, effectiveOptions, readDocumentFactory, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return (bytes, effectiveOptions, preflight);
    }

    /// <summary>Chooses a full-rewrite, append-only, or blocked path for an existing-document mutation.</summary>
    public PdfMutationPlan PlanMutation(PdfMutationOperation operation, IEnumerable<string>? fieldNames = null, PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto, CancellationToken cancellationToken = default) =>
        PlanMutation(operation, fieldNames, ReadOptions, executionPreference, signatureProfile: null, cancellationToken);

    internal PdfMutationPlan PlanMutation(PdfMutationOperation operation, IEnumerable<string>? fieldNames, PdfLoadOptions? options, PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto, CancellationToken cancellationToken = default) {
        return PlanMutation(operation, fieldNames, options, executionPreference, signatureProfile: null, cancellationToken);
    }

    private PdfMutationPlan PlanMutation(
        PdfMutationOperation operation,
        IEnumerable<string>? fieldNames,
        PdfLoadOptions? options,
        PdfMutationExecutionPreference executionPreference,
        PdfSignatureProfile? signatureProfile,
        CancellationToken cancellationToken) {
        var snapshot = GetPreflightSnapshot(options, cancellationToken);
        byte[] bytes = PdfDocumentSource.GetWholeArrayOrCopy(snapshot.Bytes);
        return PdfMutationPlanner.Plan(snapshot.Preflight, bytes, operation, fieldNames, executionPreference, snapshot.Options, signatureProfile, cancellationToken);
    }

    /// <summary>
    /// Validates signature structure, byte ranges, and preservation markers for this PDF.
    /// </summary>
    internal PdfSignatureValidationReport ValidateSignatures(PdfLoadOptions? options = null) {
        return PdfSignatureValidator.ValidateWithRevisionChanges(GetBytesForOperation(), options ?? ReadOptions);
    }

    /// <summary>Validates signature structure and delegates CMS, trust, timestamp, and revocation policy to an optional provider.</summary>
    internal PdfSignatureValidationReport ValidateSignatures(
        IPdfSignatureCryptographyProvider cryptographyProvider,
        PdfLoadOptions? options = null) {
        Guard.NotNull(cryptographyProvider, nameof(cryptographyProvider));
        return PdfSignatureValidator.ValidateWithRevisionChanges(GetBytesForOperation(), options ?? ReadOptions, cryptographyProvider);
    }

    /// <summary>
    /// Analyzes which append-only mutation actions OfficeIMO.Pdf can safely attempt for this PDF.
    /// </summary>
    public PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation() => AnalyzeAppendOnlyMutation(ReadOptions);

    internal PdfAppendOnlyMutationReport AnalyzeAppendOnlyMutation(PdfLoadOptions? options) {
        return PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(Inspect(options).Security);
    }

    /// <summary>
    /// Assesses managed page-render fidelity without rasterizing or writing image artifacts.
    /// </summary>
    /// <remarks>
    /// The result uses the same per-page capability diagnostics consumed by PNG/SVG export, keeping
    /// Type 3/CFF substitution, ICC, pattern, annotation-appearance, blend, mask, and resource gaps
    /// tied to one registry rather than a duplicate compatibility table.
    /// </remarks>
    /// <param name="renderOptions">Supplies the per-page diagnostic limits.</param>
    public PdfRenderCompatibilityReport AssessRenderCompatibility(PdfImageExportOptions? renderOptions = null) =>
        AssessRenderCompatibility(ReadOptions, renderOptions);

    internal PdfRenderCompatibilityReport AssessRenderCompatibility(
        PdfLoadOptions? options, PdfImageExportOptions? renderOptions) {
        var diagnosticOptions = (renderOptions ?? new PdfImageExportOptions()).CreateEffectiveImageExportOptions<PdfImageExportOptions>();
        var snapshot = GetReadSnapshot(options);
        var pages = new PdfRenderCompatibilityPage[snapshot.Document.Pages.Count];
        for (int index = 0; index < pages.Length; index++) {
            pages[index] = new PdfRenderCompatibilityPage(
                index + 1,
                snapshot.Document.Pages[index].GetRenderCapabilityDiagnostics(
                    diagnosticOptions.MaxDiagnosticsPerPage,
                    diagnosticOptions.MaxDiagnosticCharactersPerPage,
                    default));
        }
        return new PdfRenderCompatibilityReport(Array.AsReadOnly(pages));
    }

    /// <summary>
    /// Builds a combined PDF diagnostic report for this document.
    /// </summary>
    public PdfDiagnosticReport Diagnostics() => Diagnostics(ReadOptions);

    internal PdfDiagnosticReport Diagnostics(PdfLoadOptions? options) {
        var snapshot = GetReportSnapshot(options, CancellationToken.None);
        snapshot.Document.DemandContentExtraction("diagnostic report");
        PdfDocumentInfo info = PdfInspector.Inspect(snapshot.Bytes, snapshot.Document);
        byte[] bytes = PdfDocumentSource.GetWholeArrayOrCopy(snapshot.Bytes);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(
            bytes,
            snapshot.Options,
            () => snapshot.Document);
        return PdfDiagnostics.Analyze(bytes, snapshot.Document, info, preflight);
    }

    /// <summary>Creates a bounded debugger projection of objects, revisions, pages, resources, and content operators.</summary>
    public PdfDebuggerReport Debug(PdfDebuggerOptions? options = null) {
        return PdfDebugger.Dump(GetBytesForOperation(), options, ReadOptions);
    }

    /// <summary>
    /// Builds an optimization opportunity report for this document without modifying it.
    /// </summary>
    internal PdfOptimizationReport AnalyzeOptimization(PdfLoadOptions? options = null) {
        return PdfDiagnostics.BuildOptimizationReport(Diagnostics(options));
    }

    /// <summary>Applies dependency-free optimization and returns the candidate with action and preservation reports.</summary>
    internal PdfOptimizationActionResult Optimize(PdfOptimizationOptions? options = null) =>
        PdfOptimizer.Optimize(GetBytesForOperation(options?.CancellationToken ?? default), options, ReadOptions);

    /// <summary>Estimates the optimized size without changing the document.</summary>
    internal PdfOptimizationEstimate EstimateOptimization(PdfOptimizationOptions options) =>
        PdfOptimizer.Estimate(GetBytesForOperation(options.CancellationToken), options, ReadOptions);

    /// <summary>Applies a named deterministic lossless optimization profile.</summary>
    internal PdfOptimizationActionResult Optimize(PdfOptimizationProfile profile) =>
        PdfOptimizer.Optimize(GetBytesForOperation(), profile, ReadOptions);

    /// <summary>
    /// Plans rectangle-based redaction impact without modifying the PDF.
    /// </summary>
    internal PdfRedactionPlan PlanRedactions(IEnumerable<PdfRedactionArea> areas, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        return PdfRedactionPlanner.Plan(GetReportBytes(cancellationToken), areas, layoutOptions, options ?? ReadOptions, GetRedactionReadPages(options), cancellationToken);
    }

    /// <summary>Derives a reviewable redaction plan from literal text, regex, logical kinds, and form-field names.</summary>
    internal PdfRedactionPlan SearchRedactions(PdfRedactionSearchOptions search, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(search, nameof(search));
        return PdfRedactionPlanner.Search(GetReportBytes(search.CancellationToken), search, layoutOptions, options ?? ReadOptions, readPages: GetRedactionReadPages(options));
    }

    /// <summary>Gets stable bytes for results that can outlive borrowed input.</summary>
    internal byte[] GetReportBytes(CancellationToken cancellationToken) =>
        _source?.DetachBorrowed(cancellationToken).Bytes ?? GetBytesForOperation(cancellationToken);

    /// <summary>
    /// Creates a new PDF with intersecting text glyphs and annotations removed from the supplied redaction areas.
    /// Unsupported text mappings fall back to removal of the complete PDF text object.
    /// </summary>
    internal PdfDocument ApplyRedactions(IEnumerable<PdfRedactionArea> areas, PdfRedactionApplyOptions? applyOptions = null, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null) {
        var outputPages = new PdfRedactionReadPages();
        return ApplyMutation(input => PdfRedactionApplier.Apply(input, areas, applyOptions, layoutOptions, options ?? ReadOptions,
            sourcePages: GetRedactionReadPages(options), outputPages: outputPages), options, cancellationToken: applyOptions?.CancellationToken ?? default).KeepRedactionReadPages(options is null ? outputPages : null);
    }

    /// <summary>What earlier redactions read of this content. Other read settings or input that can still change have no record.</summary>
    private PdfRedactionReadPages? GetRedactionReadPages(PdfLoadOptions? options) =>
        options is null && _source is { DefersArtifact: false } source ? source.RedactionReadPages : null;

    /// <summary>Keeps what the check of a redaction read of the rewritten file, which is now the content of this document.</summary>
    internal PdfDocument KeepRedactionReadPages(PdfRedactionReadPages? pages) {
        if (pages is not null && _source is { DefersArtifact: false } source) source.RedactionReadPages = pages;
        return this;
    }

    /// <summary>Applies a reviewed redaction plan, including exact field removal for field-derived areas.</summary>
    internal PdfDocument ApplyRedactions(PdfRedactionPlan plan, PdfRedactionApplyOptions? applyOptions = null, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null) => ApplyMutation(input => PdfRedactionApplier.Apply(input, plan, applyOptions, layoutOptions, options ?? ReadOptions), options, cancellationToken: applyOptions?.CancellationToken ?? default);

    /// <summary>Applies a reviewed redaction plan and returns source-bound post-rewrite evidence.</summary>
    internal PdfRedactionApplyResult ApplyRedactionsWithEvidence(
        PdfRedactionPlan plan,
        PdfRedactionApplyOptions? applyOptions = null,
        PdfRedactionVerificationOptions? verificationOptions = null,
        PdfTextLayoutOptions? layoutOptions = null,
        PdfLoadOptions? options = null) {
        Guard.NotNull(plan, nameof(plan));
        CancellationToken applyCancellation = applyOptions?.CancellationToken ?? CancellationToken.None;
        applyCancellation.ThrowIfCancellationRequested();
        PdfLoadOptions? readOptions = options ?? ReadOptions;
        byte[] source = GetBytesForOperation(applyCancellation);
        PdfMutationPlan mutationPlan = PdfMutationPlanner.RequireFullRewrite(source, PdfMutationOperation.Redact, readOptions);
        applyCancellation.ThrowIfCancellationRequested();
        using PdfThemeColors.Scope themeColors = UseThemeColors();
        byte[] output = PdfRedactionApplier.Apply(
            source,
            plan,
            applyOptions,
            layoutOptions,
            readOptions,
            out PdfGeneratedOutputGrowth generatedGrowth,
            out IReadOnlyList<PdfRedactionMatch> appliedImageMatches,
            sourcePages: GetRedactionReadPages(options));
        PdfRedactionVerificationOptions effectiveVerification = verificationOptions ?? new PdfRedactionVerificationOptions {
            RequireCompleteStreamInspection = true,
            CheckManagedRendering = true
        };
        PdfLoadOptions outputReadOptions = PdfLoadOptions.ForGeneratedOutput(readOptions, source, output, generatedGrowth);
        var outputPages = new PdfRedactionReadPages();
        PdfRedactionVerificationReport verification = PdfRedactionVerification.VerifyAppliedPlan(
            output,
            plan,
            effectiveVerification,
            outputReadOptions,
            appliedImageMatches,
            allowWiderRemoval: false,
            outputPages,
            out PdfRedactionPlan? residualPlan);
        effectiveVerification.CancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<PdfRedactionMatch> residualMatches = plan.Areas.Count == 0 || verification.Issues.Any(static issue =>
            issue.Feature == "ReviewedRedactionPlanBlocked" ||
            issue.Feature == "RedactionPlanPageCountChanged" ||
            issue.Feature == "RedactionPlanPageIdentityChanged" ||
            issue.Feature == "RedactionPlanPageMissing" ||
            issue.Feature == "RedactionPlanInspectionBlocked")
            ? Array.Empty<PdfRedactionMatch>()
            : PdfRedactionVerification.FilterAppliedImageResiduals(
                residualPlan?.Matches ?? Array.Empty<PdfRedactionMatch>(),
                appliedImageMatches);
        IReadOnlyList<PdfRedactionMatch> inconclusiveMatches = FindWidgetMatchesWithReachableFieldOwners(
            source,
            output,
            plan,
            readOptions,
            outputReadOptions,
            effectiveVerification.CancellationToken);
        var evidence = new PdfRedactionEvidenceReport(
            plan,
            PdfRedactionPlan.ComputeSourceSha256(output),
            residualMatches,
            inconclusiveMatches,
            verification);
        return new PdfRedactionApplyResult(output, mutationPlan, evidence, outputReadOptions) { ReadPages = options is null ? outputPages : null };
    }

    private static IReadOnlyList<PdfRedactionMatch> FindWidgetMatchesWithReachableFieldOwners(
        byte[] source,
        byte[] output,
        PdfRedactionPlan plan,
        PdfLoadOptions? sourceReadOptions,
        PdfLoadOptions outputReadOptions,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfRedactionMatch[] widgetMatches = plan.Matches
            .Where(static match => match.Kind == PdfRedactionMatchKind.Annotation &&
                string.Equals(match.SourceSubtype, "Widget", StringComparison.OrdinalIgnoreCase))
            .ToArray();
        if (widgetMatches.Length == 0) return Array.Empty<PdfRedactionMatch>();

        IReadOnlyList<PdfFormField> sourceFields = PdfReadDocument.Open(source, sourceReadOptions, cancellationToken).FormFields;
        // A field another widget still shows stays without its value, so only one that kept a value is in doubt.
        var outputFieldNames = new HashSet<string>(
            PdfReadDocument.Open(output, outputReadOptions, cancellationToken).FormFields
                .Where(static field => !string.IsNullOrEmpty(field.Name) && (field.HasValues || field.HasDefaultValues || field.HasRichValue))
                .Select(static field => field.Name!),
            StringComparer.Ordinal);
        var inconclusive = new List<PdfRedactionMatch>();
        for (int matchIndex = 0; matchIndex < widgetMatches.Length; matchIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfRedactionMatch match = widgetMatches[matchIndex];
            PdfFormField? owner = sourceFields.FirstOrDefault(field =>
                match.ObjectNumber.HasValue &&
                (field.ObjectNumber == match.ObjectNumber ||
                 field.Widgets.Any(widget => widget.ObjectNumber == match.ObjectNumber)));
            if (owner?.Name is null || outputFieldNames.Contains(owner.Name)) {
                inconclusive.Add(match);
            }
        }

        return inconclusive.AsReadOnly();
    }

    /// <summary>
    /// Attempts to apply rectangle-based redactions, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> TryApplyRedactions(IEnumerable<PdfRedactionArea> areas, PdfRedactionApplyOptions? applyOptions = null, PdfTextLayoutOptions? layoutOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(areas, nameof(areas));
        return TryMutationOperation(
            "Apply redactions",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.Redact,
            _ => ApplyRedactions(areas, applyOptions, layoutOptions, options),
            options: options ?? ReadOptions);
    }

    /// <summary>Attempts to apply a reviewed plan and produce source-bound post-rewrite evidence.</summary>
    internal PdfOperationResult<PdfRedactionApplyResult> TryApplyRedactionsWithEvidence(
        PdfRedactionPlan plan,
        PdfRedactionApplyOptions? applyOptions = null,
        PdfRedactionVerificationOptions? verificationOptions = null,
        PdfTextLayoutOptions? layoutOptions = null,
        PdfLoadOptions? options = null) {
        Guard.NotNull(plan, nameof(plan));
        return TryMutationOperation(
            "Apply redactions with evidence",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.Redact,
            _ => ApplyRedactionsWithEvidence(plan, applyOptions, verificationOptions, layoutOptions, options),
            options: options ?? ReadOptions);
    }

    internal PdfOperationResult<T> TryOperation<T>(
        string operationName,
        PdfPreflightCapability capability,
        Func<T> operation,
        PdfLoadOptions? options = null) where T : class {
        Guard.NotNullOrWhiteSpace(operationName, nameof(operationName));
        Guard.NotNull(operation, nameof(operation));

        PdfDocumentPreflight preflight = Preflight(options);
        if (!preflight.Can(capability)) {
            return PdfOperationResult<T>.Blocked(operationName, capability, preflight);
        }

        try {
            return PdfOperationResult<T>.Success(operationName, capability, preflight, operation());
        } catch (Exception ex) {
            return PdfOperationResult<T>.Failed(operationName, capability, preflight, ex);
        }
    }

    internal PdfOperationResult<T> TryMutationOperation<T>(
        string operationName,
        PdfPreflightCapability capability,
        PdfMutationOperation mutationOperation,
        Func<PdfMutationExecutionMode, T> operation,
        IEnumerable<string>? fieldNames = null,
        PdfLoadOptions? options = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto,
        PdfSignatureProfile? signatureProfile = null,
        CancellationToken cancellationToken = default) where T : class {
        Guard.NotNullOrWhiteSpace(operationName, nameof(operationName));
        Guard.NotNull(operation, nameof(operation));

        PdfMutationPlan plan = PlanMutation(
            mutationOperation,
            fieldNames,
            options,
            executionPreference,
            signatureProfile,
            cancellationToken);
        if (!plan.CanExecute) {
            return PdfOperationResult<T>.MutationBlocked(operationName, capability, plan);
        }

        try {
            cancellationToken.ThrowIfCancellationRequested();
            T value = operation(plan.ExecutionMode);
            cancellationToken.ThrowIfCancellationRequested();
            return PdfOperationResult<T>.MutationSuccess(operationName, capability, plan, value);
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            throw;
        } catch (Exception ex) {
            return PdfOperationResult<T>.MutationFailed(operationName, capability, plan, ex);
        }
    }

    internal PdfOperationResult<T> TryMutationOperation<T>(
        string operationName,
        PdfPreflightCapability capability,
        PdfMutationOperation mutationOperation,
        Func<T> operation,
        PdfLoadOptions? options = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto,
        CancellationToken cancellationToken = default) where T : class {
        Guard.NotNull(operation, nameof(operation));
        return TryMutationOperation(
            operationName,
            capability,
            mutationOperation,
            _ => operation(),
            options: options,
            executionPreference: executionPreference,
            cancellationToken: cancellationToken);
    }

    /// <summary>Creates one PDF by merging all supplied documents in order through a single merge pass.</summary>
    internal static PdfDocument Merge(params PdfDocument[] documents) =>
        Merge((IEnumerable<PdfDocument>)documents);

    /// <summary>Creates one PDF by merging all supplied documents in order through a single merge pass.</summary>
    internal static PdfDocument Merge(IEnumerable<PdfDocument> documents) {
        return Merge(documents, CancellationToken.None);
    }

    /// <summary>
    /// Creates one PDF by merging the supplied caller-owned PDF byte payloads in order.
    /// The inputs are consumed synchronously and are not retained by the returned document.
    /// </summary>
    internal static PdfDocument MergeBytes(IEnumerable<byte[]> pdfs) {
        return MergeBytes(pdfs, CancellationToken.None);
    }

    /// <summary>
    /// Creates one PDF by merging the supplied caller-owned PDF byte payloads in order through a cancellable single merge pass.
    /// The inputs are consumed synchronously and are not retained by the returned document.
    /// </summary>
    internal static PdfDocument MergeBytes(
        IEnumerable<byte[]> pdfs,
        CancellationToken cancellationToken) {
        PdfMergeResult result = MergeByteSources(pdfs, cancellationToken);
        return LoadOwned(result.OwnedBytes, result.ReadOptions, result.ReadDocument(cancellationToken));
    }

    /// <summary>
    /// Merges the supplied caller-owned PDF byte payloads and returns the merged artifact directly.
    /// The inputs are consumed synchronously and are not retained; the returned array is owned by the caller.
    /// </summary>
    internal static byte[] MergeToBytes(params byte[][] pdfs) =>
        MergeToBytes((IEnumerable<byte[]>)pdfs, CancellationToken.None);

    /// <summary>
    /// Merges the supplied caller-owned PDF byte payloads and returns the merged artifact directly.
    /// The inputs are consumed synchronously and are not retained; the returned array is owned by the caller.
    /// </summary>
    internal static byte[] MergeToBytes(IEnumerable<byte[]> pdfs) =>
        MergeToBytes(pdfs, CancellationToken.None);

    /// <summary>
    /// Merges the supplied caller-owned PDF byte payloads through a cancellable single pass and returns the merged artifact directly.
    /// The inputs are consumed synchronously and are not retained; the returned array is owned by the caller.
    /// </summary>
    internal static byte[] MergeToBytes(
        IEnumerable<byte[]> pdfs,
        CancellationToken cancellationToken) =>
        MergeByteSources(pdfs, cancellationToken).OwnedBytes;

    private static PdfMergeResult MergeByteSources(
        IEnumerable<byte[]> pdfs,
        CancellationToken cancellationToken) {
        List<byte[]> sources = CollectMergeByteSources(pdfs, cancellationToken);
        var readOptions = new PdfLoadOptions[sources.Count];
        var readDocumentFactories = new Func<PdfReadDocument>?[sources.Count];
        for (int index = 0; index < readOptions.Length; index++) {
            readOptions[index] = PdfLoadOptions.Default;
        }
        return PdfMerger.MergeOwned(sources, readOptions, readDocumentFactories, cancellationToken);
    }

    private static List<byte[]> CollectMergeByteSources(
        IEnumerable<byte[]> pdfs,
        CancellationToken cancellationToken) {
        Guard.NotNull(pdfs, nameof(pdfs));
        cancellationToken.ThrowIfCancellationRequested();
        var sources = new List<byte[]>();
        foreach (byte[] source in pdfs) {
            cancellationToken.ThrowIfCancellationRequested();
            if (source is null) {
                throw new ArgumentException("PDF byte payloads cannot contain null entries.", nameof(pdfs));
            }
            sources.Add(source);
        }
        if (sources.Count == 0) {
            throw new ArgumentException("At least one PDF byte payload must be supplied.", nameof(pdfs));
        }
        return sources;
    }

    /// <summary>Creates one PDF by merging all supplied documents in order through a cancellable single merge pass.</summary>
    internal static PdfDocument Merge(
        IEnumerable<PdfDocument> documents,
        CancellationToken cancellationToken) {
        Guard.NotNull(documents, nameof(documents));
        cancellationToken.ThrowIfCancellationRequested();
        var sourceList = new List<PdfDocument>();
        foreach (PdfDocument document in documents) {
            cancellationToken.ThrowIfCancellationRequested();
            sourceList.Add(document);
        }
        PdfDocument[] sources = sourceList.ToArray();
        if (sources.Length == 0) {
            throw new ArgumentException("At least one PDF document must be supplied.", nameof(documents));
        }

        if (sources.Any(static document => document is null)) {
            throw new ArgumentException("PDF documents cannot contain null entries.", nameof(documents));
        }

        var bytes = new byte[sources.Length][];
        var readOptions = new PdfLoadOptions[sources.Length];
        var readDocumentFactories = new Func<PdfReadDocument>?[sources.Length];
        for (int index = 0; index < sources.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfDocument source = sources[index];
            bytes[index] = source.GetBytesForOperation(cancellationToken);
            readOptions[index] = source.ReadOptions;
            readDocumentFactories[index] = source.GetOpenedReadDocumentFactory(cancellationToken);
        }
        return MergePreparedSources(bytes, readOptions, readDocumentFactories, cancellationToken);
    }

    private static PdfDocument MergePreparedSources(
        IReadOnlyList<byte[]> bytes,
        IReadOnlyList<PdfLoadOptions> readOptions,
        IReadOnlyList<Func<PdfReadDocument>?> readDocumentFactories,
        CancellationToken cancellationToken) {
        return PdfMerger.MergeOwned(bytes, readOptions, readDocumentFactories, cancellationToken).ToDocument();
    }

    private PdfDocument MergeWith(PdfDocument document, PdfLoadOptions targetReadOptions, CancellationToken cancellationToken = default) {
        byte[] input = GetBytesForOperation(cancellationToken);
        PdfMergeResult result = PdfMerger.MergeOwned(
            new[] { input, document.GetBytesForOperation(cancellationToken) },
            new[] { targetReadOptions, document.ReadOptions },
            new[] { GetOpenedReadDocumentFactory(targetReadOptions, cancellationToken), document.GetOpenedReadDocumentFactory(cancellationToken) },
            cancellationToken);
        return WithBytes(input, result.OwnedBytes, result.ReadOptions, nameof(MergeWith), result.ReadDocument(cancellationToken), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Attempts to merge this PDF with another loaded or generated PDF, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> MergeWithResult(PdfDocument document, PdfLoadOptions? options = null) {
        Guard.NotNull(document, nameof(document));
        return TryMutationOperation("Merge documents", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.MergeDocuments, _ => MergeWith(document, options ?? ReadOptions), options: options);
    }

    private PdfDocument MergeWith(byte[] pdf, PdfLoadOptions targetReadOptions, CancellationToken cancellationToken = default) {
        byte[] input = GetBytesForOperation(cancellationToken);
        PdfMergeResult result = PdfMerger.MergeOwned(
            new[] { input, pdf },
            new[] { targetReadOptions, PdfLoadOptions.Default },
            new Func<PdfReadDocument>?[] { GetOpenedReadDocumentFactory(targetReadOptions, cancellationToken), null },
            cancellationToken);
        return WithBytes(input, result.OwnedBytes, result.ReadOptions, nameof(MergeWith), result.ReadDocument(cancellationToken), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Attempts to merge this PDF with another PDF byte payload, returning diagnostics when blocked or failed.
    /// The input is consumed synchronously and is not retained by the result.
    /// </summary>
    internal PdfOperationResult<PdfDocument> MergeWithResult(byte[] pdf, PdfLoadOptions? options = null) {
        Guard.NotNull(pdf, nameof(pdf));
        return TryMutationOperation("Merge documents", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.MergeDocuments, _ => MergeWith(pdf, options ?? ReadOptions), options: options);
    }

    private PdfDocument MergeWith(string path, PdfLoadOptions targetReadOptions) {
        return MergeWith(PdfDocumentSource.FromPath(path, options: null).Bytes, targetReadOptions);
    }

    /// <summary>
    /// Attempts to merge this PDF with another PDF file, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> MergeWithResult(string path, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        return TryMutationOperation("Merge documents", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.MergeDocuments, _ => MergeWith(path, options ?? ReadOptions), options: options);
    }

    private PdfDocument MergeWith(Stream stream, PdfLoadOptions targetReadOptions) {
        if (!stream.CanRead) {
            throw new ArgumentException("Stream must be readable.", nameof(stream));
        }

        return MergeWith(PdfDocumentSource.FromRemainingStream(stream, options: null).Bytes, targetReadOptions);
    }

    /// <summary>
    /// Attempts to merge this PDF with another readable PDF stream, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> MergeWithResult(Stream stream, PdfLoadOptions? options = null) {
        Guard.NotNull(stream, nameof(stream));
        return TryMutationOperation("Merge documents", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.MergeDocuments, _ => MergeWith(stream, options ?? ReadOptions), options: options);
    }

    /// <summary>
    /// Paints visual annotation appearance streams into page content where supported and removes the annotations.
    /// </summary>
    public void FlattenVisualAnnotations(CancellationToken cancellationToken = default) =>
        Adopt(FlattenVisualAnnotationsWithReadOptions(ReadOptions, cancellationToken));

    /// <summary>
    /// Attempts to flatten visual annotation appearance streams, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> FlattenVisualAnnotationsResult(PdfLoadOptions? options = null) =>
        FlattenVisualAnnotationsResult(options, CancellationToken.None);

    /// <summary>Attempts to flatten supported annotation appearances with cooperative cancellation.</summary>
    internal PdfOperationResult<PdfDocument> FlattenVisualAnnotationsResult(PdfLoadOptions? options, CancellationToken cancellationToken) {
        return TryMutationOperation("Flatten visual annotations", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ModifyAnnotations,
            _ => FlattenVisualAnnotationsWithReadOptions(options ?? ReadOptions, cancellationToken),
            options: options, cancellationToken: cancellationToken);
    }

    private PdfDocument FlattenVisualAnnotationsWithReadOptions(PdfLoadOptions readOptions, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] input = GetBytesForOperation(cancellationToken);
        PdfAnnotationEditResult result = PdfAnnotationEditor.FlattenAnnotations(input,
            new PdfAnnotationFlattenOptions { CancellationToken = cancellationToken }, readOptions, cancellationToken: cancellationToken);
        return WithBytes(input, result.Bytes, result.OutputReadOptions,
            operationName: nameof(FlattenVisualAnnotations),
            diagnostics: result.TextEncodingDiagnostics.Select(static diagnostic => diagnostic.Message).ToArray(), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Attempts to append a metadata-only incremental revision, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendMetadataRevisionResult(
        string? title = null,
        string? author = null,
        string? subject = null,
        string? keywords = null,
        PdfLoadOptions? options = null,
        bool createXmpMetadata = false) {
        return TryMutationOperation(
            "Append metadata revision",
            PdfPreflightCapability.AppendMetadataRevision,
            PdfMutationOperation.UpdateMetadata,
            _ => AppendMetadataRevision(title, author, subject, keywords, options ?? ReadOptions, createXmpMetadata),
            options: options,
            executionPreference: PdfMutationExecutionPreference.RequireAppendOnly);
    }

    private PdfDocument AppendMetadataRevision(
        string? title,
        string? author,
        string? subject,
        string? keywords,
        PdfLoadOptions? readOptions,
        bool createXmpMetadata = false,
        CancellationToken cancellationToken = default) {
        return ApplyMutation(
            input => PdfIncrementalUpdater.UpdateMetadata(
                input,
                title,
                author,
                subject,
                keywords,
                readOptions,
                createXmpMetadata,
                cancellationToken),
            readOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Appends an external-signature placeholder as an incremental revision for a later CMS, CAdES, or timestamp signature.
    /// </summary>
    internal PdfExternalSignaturePreparation PrepareExternalSignature(PdfExternalSignatureOptions? signatureOptions = null) {
        using PdfThemeColors.Scope themeColors = UseThemeColors();
        return PdfIncrementalUpdater.PrepareExternalSignature(GetBytesForOperation(), signatureOptions, ReadOptions);
    }

    /// <summary>Completes a persisted external-signature placeholder with detached CMS or timestamp bytes.</summary>
    internal PdfDocument CompleteExternalSignature(byte[] signatureContents) {
        Guard.NotNull(signatureContents, nameof(signatureContents));
        return ApplyMutation(
            input => PdfIncrementalUpdater.ApplyExternalSignature(input, signatureContents, ReadOptions),
            operationName: "CompleteExternalSignature");
    }

    /// <summary>Prepares, externally signs, and applies a PDF signature without placing key-storage logic in OfficeIMO.Pdf.</summary>
    internal PdfExternalSignatureCompletion SignExternal(
        IPdfExternalSigner signer,
        PdfExternalSignatureOptions? signatureOptions = null) {
        Guard.NotNull(signer, nameof(signer));
        using PdfThemeColors.Scope themeColors = UseThemeColors();
        return PdfIncrementalUpdater.SignExternal(GetBytesForOperation(), signer, signatureOptions, ReadOptions);
    }

    internal PdfUnsignedDerivativeResult CreateUnsignedDerivative(System.Threading.CancellationToken cancellationToken = default) =>
        PdfRedactionApplier.CreateUnsignedDerivative(GetBytesForOperation(cancellationToken), ReadOptions, cancellationToken);

    /// <summary>
    /// Attempts to append an external-signature placeholder revision, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfExternalSignaturePreparation> PrepareExternalSignatureResult(PdfExternalSignatureOptions? signatureOptions = null, PdfLoadOptions? options = null) {
        PdfExternalSignatureOptions effectiveOptions = signatureOptions ?? new PdfExternalSignatureOptions();
        return TryMutationOperation(
            "Prepare external signature",
            PdfPreflightCapability.PrepareExternalSignatureRevision,
            PdfMutationOperation.PrepareExternalSignature,
            _ => PrepareExternalSignature(effectiveOptions),
            fieldNames: new[] { effectiveOptions.FieldName },
            options: options,
            signatureProfile: PdfIncrementalUpdater.ResolveSignatureProfile(effectiveOptions));
    }

    /// <summary>
    /// Changes the title, author, subject and keywords. Null values keep the current value; empty strings clear it.
    /// </summary>
    /// <param name="changes">The properties to change. Only <see cref="PdfDocumentProperties.Title"/>,
    /// <see cref="PdfDocumentProperties.Author"/>, <see cref="PdfDocumentProperties.Subject"/> and
    /// <see cref="PdfDocumentProperties.Keywords"/> can be changed here; use <see cref="ReplaceProperties"/> for the others.</param>
    /// <param name="options">Whether a loaded PDF gets an incremental revision and whether XMP is updated too.
    /// A generated document applies the values to its next save and ignores these settings.</param>
    /// <param name="cancellationToken">Cancels the edit before the document changes.</param>
    public void UpdateProperties(PdfDocumentProperties changes, PdfMetadataUpdateOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(changes, nameof(changes));
        if (changes.TrappingStatus is not null || changes.Created is not null || changes.Modified is not null ||
            changes.PdfXVersion is not null || changes.PdfXConformance is not null) {
            throw new ArgumentException("UpdateProperties changes the title, author, subject and keywords. Use ReplaceProperties to set the other properties.", nameof(changes));
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (_source is null) {
            EnsureGeneratedDocument();
            if (changes.Title is not null) _title = changes.Title.Length == 0 ? null : changes.Title;
            if (changes.Author is not null) _author = changes.Author.Length == 0 ? null : changes.Author;
            if (changes.Subject is not null) _subject = changes.Subject.Length == 0 ? null : changes.Subject;
            if (changes.Keywords is not null) _keywords = changes.Keywords.Length == 0 ? null : changes.Keywords;
            return;
        }

        PdfLoadOptions readOptions = ReadOptions;
        bool appendRevision = options?.AppendRevision == true;
        bool synchronizeXmp = options?.SynchronizeXmp == true;
        PdfDocument edited = appendRevision
            ? synchronizeXmp
                ? ApplyMutation(input => PdfIncrementalUpdater.SynchronizeMetadata(input, changes.Title, changes.Author, changes.Subject, changes.Keywords, readOptions, createXmpMetadata: true),
                    readOptions, nameof(UpdateProperties), cancellationToken)
                : AppendMetadataRevision(changes.Title, changes.Author, changes.Subject, changes.Keywords, readOptions, createXmpMetadata: false, cancellationToken)
            : synchronizeXmp
                ? SynchronizeMetadata(changes.Title, changes.Author, changes.Subject, changes.Keywords, createXmpMetadata: true, readOptions, cancellationToken)
                : UpdateMetadata(changes.Title, changes.Author, changes.Subject, changes.Keywords, readOptions, cancellationToken);
        Adopt(edited);
    }

    private PdfDocument UpdateMetadata(string? title, string? author, string? subject, string? keywords, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) =>
        ApplyMutation(input => PdfMetadataEditor.UpdateMetadata(input, title, author, subject, keywords, readOptions, cancellationToken),
            readOptions, cancellationToken: cancellationToken);

    private PdfDocument SynchronizeMetadata(
        string? title,
        string? author,
        string? subject,
        string? keywords,
        bool createXmpMetadata,
        PdfLoadOptions? readOptions,
        CancellationToken cancellationToken = default) => ApplyMutation(input => PdfMetadataEditor.SynchronizeMetadata(
            input, title, author, subject, keywords, createXmpMetadata, readOptions, cancellationToken),
            readOptions, cancellationToken: cancellationToken);

    /// <summary>
    /// Attempts an Info/XMP synchronization through the planner-selected full-rewrite or append-only path.
    /// </summary>
    internal PdfOperationResult<PdfDocument> SynchronizeMetadataResult(
        string? title = null,
        string? author = null,
        string? subject = null,
        string? keywords = null,
        bool createXmpMetadata = true,
        PdfLoadOptions? options = null) {
        return TryMutationOperation(
            "Synchronize Info and XMP metadata",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.SynchronizeMetadata,
            mode => mode == PdfMutationExecutionMode.AppendOnly
                ? ApplyMutation(
                    input => PdfIncrementalUpdater.SynchronizeMetadata(
                        input,
                        title,
                        author,
                        subject,
                        keywords,
                        options ?? ReadOptions,
                        createXmpMetadata),
                    options ?? ReadOptions)
                : SynchronizeMetadata(title, author, subject, keywords, createXmpMetadata, options ?? ReadOptions),
            options: options);
    }

    /// <summary>
    /// Reports what would leave with this PDF: document information and XMP metadata, comments, optional-content layers, attachments,
    /// bookmarks, scripts and other active content, and Content Credentials. Nothing is changed.
    /// </summary>
    /// <param name="cancellationToken">Cancels the inspection.</param>
    public OfficeHiddenDataReport InspectHiddenData(System.Threading.CancellationToken cancellationToken = default) =>
        PdfHiddenData.Inspect(GetBytesForOperation(cancellationToken), ReadOptions, cancellationToken);

    /// <summary>
    /// Removes the selected hidden data through one verified full rewrite and returns the cleaned bytes with a report of every finding.
    /// This document is not changed; load <see cref="OfficeHiddenDataResult.ToBytes"/> to keep working with the cleaned copy.
    /// </summary>
    /// <remarks>
    /// The rewritten PDF is inspected again before it is returned, and the call throws when a selected item remains or when anything
    /// outside the selection changed. Content Credentials sign the whole file, so they are always removed and the finding says so.
    /// Signed PDFs are refused, because the rewrite would invalidate their signatures. <see cref="OfficeHiddenDataKinds.ActiveContent"/> removes
    /// JavaScript, launch, form-submission, remote go-to and media actions, rich media, and links whose scheme is not http, https, mailto or tel;
    /// ordinary web, mail and phone links stay. With <see cref="OfficeHiddenDataKinds.Attachments"/> and
    /// <see cref="OfficeHiddenDataOptions.QuarantineAttachments"/>, the removed embedded files come back in <see cref="OfficeHiddenDataResult.Quarantined"/>;
    /// attached Content Credentials come back whenever quarantine is on, because they are always removed.
    /// </remarks>
    /// <param name="options">Categories to remove; defaults to <see cref="OfficeHiddenDataKinds.Default"/>.</param>
    /// <param name="cancellationToken">Cancels the removal.</param>
    public OfficeHiddenDataResult RemoveHiddenData(OfficeHiddenDataOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
        RemoveHiddenDataCore(options, maximumOutputBytes: null, cancellationToken).Result;

    internal PdfHiddenDataRemoval RemoveHiddenDataCore(OfficeHiddenDataOptions? options, long? maximumOutputBytes, System.Threading.CancellationToken cancellationToken) =>
        PdfHiddenData.Remove(GetBytesForOperation(cancellationToken), options, ReadOptions, maximumOutputBytes, cancellationToken);

    /// <summary>Runs the sanitization engine with an explicit engine policy.</summary>
    internal PdfSanitizationResult Sanitize(PdfSanitizationOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return PdfSanitizer.Sanitize(GetBytesForOperation(options?.CancellationToken ?? default), options, ReadOptions);
    }

    /// <summary>Inspects what an explicit engine policy would remove without modifying the PDF.</summary>
    internal PdfSanitizationReport InspectSanitization(PdfSanitizationOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return PdfSanitizer.Inspect(GetBytesForOperation(options?.CancellationToken ?? default), options, ReadOptions);
    }

    /// <summary>
    /// Attempts to create a new PDF with updated metadata, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> UpdateMetadataResult(string? title = null, string? author = null, string? subject = null, string? keywords = null, PdfLoadOptions? options = null) {
        return TryMutationOperation(
            "Update metadata",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.UpdateMetadata,
            mode => mode == PdfMutationExecutionMode.AppendOnly
                ? AppendMetadataRevision(title, author, subject, keywords, options ?? ReadOptions)
                : UpdateMetadata(title, author, subject, keywords, options ?? ReadOptions),
            options: options);
    }

    /// <summary>
    /// Replaces the document properties with exactly the supplied values; properties left null are removed.
    /// </summary>
    public void ReplaceProperties(PdfDocumentProperties metadata, CancellationToken cancellationToken = default) {
        Guard.NotNull(metadata, nameof(metadata));
        Adopt(ReplaceMetadata(metadata, ReadOptions, cancellationToken));
    }

    private PdfDocument ReplaceMetadata(PdfDocumentProperties metadata, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) =>
        ApplyMutation(input => PdfMetadataEditor.ReplaceMetadata(input, metadata, readOptions, cancellationToken),
            readOptions, cancellationToken: cancellationToken);

    /// <summary>
    /// Attempts to create a new PDF with exactly the supplied metadata, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> ReplaceMetadataResult(PdfDocumentProperties metadata, PdfLoadOptions? options = null) {
        Guard.NotNull(metadata, nameof(metadata));
        return TryMutationOperation(
            "Replace metadata",
            PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.UpdateMetadata,
            _ => ReplaceMetadata(metadata, options ?? ReadOptions),
            options: options,
            executionPreference: PdfMutationExecutionPreference.RequireFullRewrite);
    }
}
