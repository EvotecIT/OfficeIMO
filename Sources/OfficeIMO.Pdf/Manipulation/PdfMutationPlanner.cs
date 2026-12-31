namespace OfficeIMO.Pdf;

/// <summary>Chooses a proven full-rewrite, append-only, or blocked path for existing-document mutations.</summary>
internal static class PdfMutationPlanner {
    /// <summary>Plans a mutation and throws a typed exception carrying the plan when no proven path exists.</summary>
    public static PdfMutationPlan Require(
        byte[] pdf,
        PdfMutationOperation operation,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto,
        PdfSignatureProfile? signatureProfile = null,
        CancellationToken cancellationToken = default) {
        return RequireExecutable(Plan(pdf, operation, options, fieldNames, executionPreference, signatureProfile, cancellationToken));
    }

    /// <summary>
    /// Requires a proven path and returns the parse the plan was made from, so the edit does not read the file again.
    /// </summary>
    internal static (PdfMutationPlan Plan, PdfReadDocument Document) RequireDocument(
        byte[] pdf, PdfMutationOperation operation, PdfLoadOptions options, CancellationToken cancellationToken) {
        PdfReadDocument? document = null;
        PdfReadDocument Open() => document ??= PdfReadDocument.Open(pdf, options, cancellationToken);
        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf, options, Open, cancellationToken);
        PdfMutationPlan plan = RequireExecutable(Plan(preflight, pdf, operation, options: options, cancellationToken: cancellationToken));
        return (plan, Open());
    }

    private static PdfMutationPlan RequireExecutable(PdfMutationPlan plan) {
        if (!plan.CanExecute) {
            // Signature preparation retains its resource admission error before a signer can be invoked.
            plan.Preflight.RethrowTypedReadFailure(includeResourceLimits: plan.Operation == PdfMutationOperation.PrepareExternalSignature);
            throw new PdfMutationBlockedException(plan);
        }

        return plan;
    }

    /// <summary>Requires the shared planner to prove a full-rewrite path for an existing-document editor.</summary>
    public static PdfMutationPlan RequireFullRewrite(
        byte[] pdf,
        PdfMutationOperation operation,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        CancellationToken cancellationToken = default) =>
        Require(pdf, operation, options, fieldNames, PdfMutationExecutionPreference.RequireFullRewrite,
            cancellationToken: cancellationToken);

    /// <summary>Requires a proven full rewrite, from a preflight already made of the same bytes with the same options.</summary>
    internal static PdfMutationPlan RequireFullRewrite(PdfDocumentPreflight preflight, byte[] pdf, PdfMutationOperation operation, PdfLoadOptions? options, CancellationToken cancellationToken) =>
        RequireExecutable(Plan(preflight, pdf, operation, executionPreference: PdfMutationExecutionPreference.RequireFullRewrite, options: options, cancellationToken: cancellationToken));

    /// <summary>Allows the canonical catalog-rooted page-content rewriter to preserve an existing AcroForm graph.</summary>
    /// <returns>The preflight, so the edit does not inspect the file again.</returns>
    internal static PdfDocumentPreflight RequireCatalogPreservingPageContentRewrite(byte[] pdf, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(pdf, nameof(pdf));
        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf, options, cancellationToken);
        bool supported = preflight.CanRead;
        for (int index = 0; supported && index < preflight.RewriteBlockers.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfRewriteBlockerKind blocker = preflight.RewriteBlockers[index].Kind;
            if (blocker == PdfRewriteBlockerKind.Forms) continue;
            if (blocker == PdfRewriteBlockerKind.Encryption &&
                CanUseAuthenticatedEncryptedRewrite(preflight, PdfMutationOperation.ModifyPageContent)) continue;
            supported = false;
        }
        if (!supported) {
            throw new PdfMutationBlockedException(Plan(
                preflight,
                pdf,
                PdfMutationOperation.ModifyPageContent,
                executionPreference: PdfMutationExecutionPreference.RequireFullRewrite,
                options: options, cancellationToken: cancellationToken));
        }
        return preflight;
    }

    /// <summary>
    /// Requires a full rewrite while sharing the canonical parse used by preflight with the mutation implementation.
    /// </summary>
    internal static (PdfMutationPlan Plan, PdfReadDocument Document) RequireFullRewriteDocument(
        byte[] pdf,
        PdfMutationOperation operation,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        CancellationToken cancellationToken = default) =>
        RequireFullRewriteDocumentCore(pdf, operation, options, fieldNames, documentFactory: null, cancellationToken);

    /// <summary>
    /// Requires a full rewrite while reusing a canonical parse already owned by the caller.
    /// </summary>
    internal static (PdfMutationPlan Plan, PdfReadDocument Document) RequireFullRewriteDocument(
        byte[] pdf,
        PdfMutationOperation operation,
        PdfReadDocument document,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(document, nameof(document));
        return RequireFullRewriteDocumentCore(pdf, operation, options, fieldNames, () => document, cancellationToken);
    }

    /// <summary>
    /// Requires a full rewrite while lazily reusing a canonical parse owned by the caller.
    /// The factory executes inside preflight so parser failures retain the standard mutation diagnostics.
    /// </summary>
    internal static (PdfMutationPlan Plan, PdfReadDocument Document) RequireFullRewriteDocument(
        byte[] pdf,
        PdfMutationOperation operation,
        Func<PdfReadDocument> documentFactory,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(documentFactory, nameof(documentFactory));
        return RequireFullRewriteDocumentCore(pdf, operation, options, fieldNames, documentFactory, cancellationToken);
    }

    private static (PdfMutationPlan Plan, PdfReadDocument Document) RequireFullRewriteDocumentCore(
        byte[] pdf,
        PdfMutationOperation operation,
        PdfLoadOptions? options,
        IEnumerable<string>? fieldNames,
        Func<PdfReadDocument>? documentFactory,
        CancellationToken cancellationToken) {
        Guard.NotNull(pdf, nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        PdfReadDocument? document = null;
        Func<PdfReadDocument> sharedDocumentFactory =
            () => document ??= documentFactory?.Invoke() ?? PdfReadDocument.Open(pdf, effectiveOptions, cancellationToken);
        bool transfersUnchangedPages = operation == PdfMutationOperation.ExtractPages ||
            operation == PdfMutationOperation.MergeDocuments || operation == PdfMutationOperation.OrganizePages || operation == PdfMutationOperation.ImportPages;
        PdfDocumentPreflight preflight = transfersUnchangedPages
            ? PdfInspector.PreflightPageTransfer(
                pdf,
                effectiveOptions,
                sharedDocumentFactory,
                cancellationToken)
            : PdfInspector.Preflight(
                pdf,
                effectiveOptions,
                sharedDocumentFactory,
                cancellationToken);
        PdfMutationPlan plan = Plan(
            preflight,
            pdf,
            operation,
            fieldNames,
            PdfMutationExecutionPreference.RequireFullRewrite,
            effectiveOptions, cancellationToken: cancellationToken);
        if (!plan.CanExecute) {
            // Blocked plans escape through PdfMutationBlockedException. Rebuild them from the
            // complete public preflight contract so diagnostics never imply that content
            // capabilities were checked by the page-transfer fast path.
            if (transfersUnchangedPages) {
                preflight = PdfInspector.Preflight(
                    pdf,
                    effectiveOptions,
                    sharedDocumentFactory,
                    cancellationToken);
                plan = Plan(
                    preflight,
                    pdf,
                    operation,
                    fieldNames,
                    PdfMutationExecutionPreference.RequireFullRewrite,
                    effectiveOptions, cancellationToken: cancellationToken);
            }
            plan.Preflight.RethrowTypedReadFailure();
            throw new PdfMutationBlockedException(plan);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return (plan, document ??= documentFactory?.Invoke() ?? PdfReadDocument.Open(pdf, effectiveOptions, cancellationToken));
    }

    /// <summary>Requires the shared planner to prove an append-only path for an existing-document editor.</summary>
    public static PdfMutationPlan RequireAppendOnly(
        byte[] pdf,
        PdfMutationOperation operation,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        PdfSignatureProfile? signatureProfile = null,
        CancellationToken cancellationToken = default) =>
        Require(pdf, operation, options, fieldNames, PdfMutationExecutionPreference.RequireAppendOnly, signatureProfile, cancellationToken);

    /// <summary>Plans a mutation for a PDF byte array.</summary>
    public static PdfMutationPlan Plan(
        byte[] pdf,
        PdfMutationOperation operation,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto,
        PdfSignatureProfile? signatureProfile = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentPreflight preflight = PdfInspector.Preflight(pdf, options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfMutationPlan plan = Plan(preflight, pdf, operation, fieldNames, executionPreference, options, signatureProfile, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return plan;
    }

    /// <summary>Plans a mutation for a readable PDF stream.</summary>
    public static PdfMutationPlan Plan(
        Stream input,
        PdfMutationOperation operation,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto,
        CancellationToken cancellationToken = default) {
        PdfDocumentSource source = PdfDocumentSource.FromRemainingStream(input, options, cancellationToken);
        return Plan(source.Bytes, operation, source.Options, fieldNames, executionPreference, cancellationToken: cancellationToken);
    }

    /// <summary>Plans a mutation for a PDF file.</summary>
    public static PdfMutationPlan Plan(
        string inputPath,
        PdfMutationOperation operation,
        PdfLoadOptions? options = null,
        IEnumerable<string>? fieldNames = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto,
        CancellationToken cancellationToken = default) {
        PdfDocumentSource source = PdfDocumentSource.FromPath(inputPath, options, cancellationToken);
        return Plan(source.Bytes, operation, source.Options, fieldNames, executionPreference, cancellationToken: cancellationToken);
    }

    /// <summary>Plans a mutation from an existing general preflight report.</summary>
    public static PdfMutationPlan Plan(
        PdfDocumentPreflight preflight,
        PdfMutationOperation operation,
        IEnumerable<string>? fieldNames = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto) {
        Guard.NotNull(preflight, nameof(preflight));
        return PlanCore(
            preflight,
            operation,
            fieldNames,
            executionPreference,
            finalizationReservationValidated: operation != PdfMutationOperation.FinalizeExternalSignature,
            metadataPreservationValidated: !RequiresMetadataPreservationValidation(operation),
            signatureProfile: null);
    }

    /// <summary>Plans a mutation from a shared preflight while retaining source bytes for reservation validation.</summary>
    internal static PdfMutationPlan Plan(
        PdfDocumentPreflight preflight,
        byte[] pdf,
        PdfMutationOperation operation,
        IEnumerable<string>? fieldNames = null,
        PdfMutationExecutionPreference executionPreference = PdfMutationExecutionPreference.Auto,
        PdfLoadOptions? options = null,
        PdfSignatureProfile? signatureProfile = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(preflight, nameof(preflight));
        Guard.NotNull(pdf, nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        bool finalizationReservationValidated = operation != PdfMutationOperation.FinalizeExternalSignature ||
            PdfIncrementalUpdater.HasFinalizableExternalSignatureReservation(pdf, preflight.Probe.Security);
        // A raw trailer is insufficient to prove metadata preservation after structural parsing failed.
        bool metadataPreservationValidated = !RequiresMetadataPreservationValidation(operation) ||
            preflight.CanPreserveXmpMetadataAppendOnly(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return PlanCore(preflight, operation, fieldNames, executionPreference, finalizationReservationValidated, metadataPreservationValidated, signatureProfile);
    }

    private static PdfMutationPlan PlanCore(
        PdfDocumentPreflight preflight,
        PdfMutationOperation operation,
        IEnumerable<string>? fieldNames,
        PdfMutationExecutionPreference executionPreference,
        bool finalizationReservationValidated,
        bool metadataPreservationValidated,
        PdfSignatureProfile? signatureProfile) {
        ValidateOperation(operation);
        ValidateExecutionPreference(executionPreference);

        string[] requestedFields = NormalizeFieldNames(fieldNames);
        PdfDocumentSecurityInfo security = preflight.Probe.Security;
        PdfAppendOnlyMutationReport appendOnly = PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(security, requestedFields);
        bool fullRewriteImplemented = IsFullRewriteImplemented(operation);
        bool appendOnlyImplemented = IsAppendOnlyImplemented(operation);
        bool fullRewriteCapability = CanFullRewrite(preflight, operation);
        bool securityRewrite = operation == PdfMutationOperation.ChangeEncryption && fullRewriteCapability;
        bool requiresAppendOnly = RequiresAppendOnlyForOperation(security, operation);
        bool unsignedSignatureFieldRewrite = operation == PdfMutationOperation.ModifyAcroForm && CanFullRewriteUnsignedSignatureFields(security);
        bool normalizedObjectGraphRewrite = (operation == PdfMutationOperation.MergeDocuments ||
            operation == PdfMutationOperation.Optimize || operation == PdfMutationOperation.ModifyPageTree ||
            operation == PdfMutationOperation.Redact && preflight.CanNormalizeRedactionObjectGraph ||
            operation == PdfMutationOperation.NormalizePageRotation || operation == PdfMutationOperation.OrganizePages || operation == PdfMutationOperation.ImportPages) &&
            CanNormalizeObjectGraphSource(preflight, operation);
        bool authorizedEncryptedRewrite = security.HasEncryption && CanUseAuthenticatedEncryptedRewrite(preflight, operation);
        bool certificationRequiresFirstSignature =
            operation == PdfMutationOperation.PrepareExternalSignature &&
            signatureProfile == PdfSignatureProfile.Certification &&
            HasExistingSignedRevision(security);
        bool fullRewriteAvailable =
            fullRewriteImplemented &&
            fullRewriteCapability &&
            (securityRewrite ||
                (!requiresAppendOnly &&
                (!security.BlocksOfficeIMOFullRewriteMutation || unsignedSignatureFieldRewrite || normalizedObjectGraphRewrite || authorizedEncryptedRewrite || CanExtractPagesViaNormalization(preflight, operation))));
        bool appendOnlyAvailable = preflight.UncheckedDocumentInfo is not null &&
            appendOnlyImplemented &&
            CanAppend(appendOnly, operation, finalizationReservationValidated) &&
            PdfPermissionAuthorization.CanMutate(security, preflight.PermissionPolicy, operation) &&
            metadataPreservationValidated &&
            !certificationRequiresFirstSignature &&
            !BlocksActiveContentPreservingMutation(preflight, operation);

        bool incompleteObjectGraph = preflight.RewriteBlockers.Any(static blocker => blocker.Kind == PdfRewriteBlockerKind.IncompleteObjectGraph);
        if (incompleteObjectGraph) {
            fullRewriteAvailable = false;
            appendOnlyAvailable = false;
        }

        // The catalog-preserving extraction writer copies every catalog-reachable object, so a missing or mismatched
        // reference anywhere in that graph refuses extraction before writing, as the page-graph check does.
        string? extractionGraphFailure = operation == PdfMutationOperation.ExtractPages && fullRewriteAvailable
            ? preflight.CatalogPreservingExtractionGraphFailure?.Value
            : null;
        if (extractionGraphFailure is not null) fullRewriteAvailable = false;

        PdfMutationExecutionMode mode;
        if (executionPreference == PdfMutationExecutionPreference.RequireFullRewrite) {
            mode = fullRewriteAvailable ? PdfMutationExecutionMode.FullRewrite : PdfMutationExecutionMode.Blocked;
        } else if (executionPreference == PdfMutationExecutionPreference.RequireAppendOnly || RequiresAppendOnlyByDefinition(operation)) {
            mode = appendOnlyAvailable ? PdfMutationExecutionMode.AppendOnly : PdfMutationExecutionMode.Blocked;
        } else if (appendOnlyAvailable && (security.HasEncryption || AppendsBesideCompactObjects(security, operation))) {
            mode = PdfMutationExecutionMode.AppendOnly;
        } else if (fullRewriteAvailable) {
            mode = PdfMutationExecutionMode.FullRewrite;
        } else if (appendOnlyAvailable) {
            mode = PdfMutationExecutionMode.AppendOnly;
        } else {
            mode = PdfMutationExecutionMode.Blocked;
        }

        IReadOnlyList<PdfMutationStructure> structures = GetAffectedStructures(operation);
        IReadOnlyList<PdfMutationPermissionCheck> permissions = GetPermissionChecks(operation, mode);
        IReadOnlyList<PdfMutationProof> proofs = GetRequiredProofs(operation, mode, security, operation == PdfMutationOperation.Redact && preflight.HasCompressedRedactionStructures);
        IReadOnlyList<string> blockers = mode == PdfMutationExecutionMode.Blocked
            ? GetBlockerCodes(preflight, appendOnly, operation, fullRewriteImplemented, appendOnlyImplemented, security, certificationRequiresFirstSignature)
            : Array.Empty<string>();
        if (incompleteObjectGraph) {
            var sourceBlockers = blockers.ToList();
            Add(sourceBlockers, "Source.IncompleteObjectGraph");
            blockers = sourceBlockers.AsReadOnly();
        }
        if (mode == PdfMutationExecutionMode.Blocked && extractionGraphFailure is not null) {
            var graphBlockers = blockers.ToList();
            Add(graphBlockers, "FullRewrite." + PdfRewriteBlockerKind.InvalidObjectReferences);
            blockers = graphBlockers.AsReadOnly();
        }
        if (mode == PdfMutationExecutionMode.Blocked &&
            operation == PdfMutationOperation.FinalizeExternalSignature &&
            !finalizationReservationValidated) {
            var reservationBlockers = blockers.ToList();
            Add(reservationBlockers, "SignatureReservation.Invalid");
            blockers = reservationBlockers.AsReadOnly();
        }
        // An edit plans every input and reads only the decision, so the records are built when a caller asks for them.
        Func<IReadOnlyList<PdfMutationCapabilityRecord>> capabilityRecords = () => BuildCapabilityRecords(
            operation,
            structures,
            fullRewriteImplemented,
            appendOnlyImplemented,
            fullRewriteAvailable,
            appendOnlyAvailable,
            permissions,
            proofs,
            blockers);
        IReadOnlyList<string> warnings = GetWarnings(preflight, appendOnly, operation, mode, security);
        IReadOnlyList<string> diagnostics = GetDiagnostics(preflight, appendOnly, operation, mode, blockers, fullRewriteCapability, appendOnlyAvailable, security);
        if (mode == PdfMutationExecutionMode.Blocked && extractionGraphFailure is not null)
            diagnostics = diagnostics.Concat(new[] { extractionGraphFailure }).ToList().AsReadOnly();

        return new PdfMutationPlan(
            operation,
            executionPreference,
            mode,
            preflight,
            appendOnly,
            fullRewriteAvailable,
            appendOnlyAvailable,
            structures,
            capabilityRecords,
            permissions,
            proofs,
            blockers,
            warnings,
            diagnostics);
    }

    private static bool RequiresMetadataPreservationValidation(PdfMutationOperation operation) =>
        operation == PdfMutationOperation.UpdateMetadata ||
        operation == PdfMutationOperation.SynchronizeMetadata;

    private static bool CanFullRewrite(PdfDocumentPreflight preflight, PdfMutationOperation operation) {
        switch (operation) {
            case PdfMutationOperation.UpdateMetadata:
                return CanRewriteAllowingAuthorizedEncryption(preflight, operation);
            case PdfMutationOperation.SynchronizeMetadata:
                return CanSynchronizeMetadata(preflight);
            case PdfMutationOperation.Sanitize:
                return CanSanitize(preflight);
            case PdfMutationOperation.ModifyJavaScript:
                return CanModifyJavaScript(preflight);
            case PdfMutationOperation.ModifyAttachments:
                return CanModifyAttachments(preflight);
            case PdfMutationOperation.FillFormFields:
                return preflight.CanFillSimpleFormFields;
            case PdfMutationOperation.FlattenFormFields:
                return preflight.CanFlattenSimpleFormFields;
            case PdfMutationOperation.FillAndFlattenFormFields:
                return preflight.CanFillAndFlattenSimpleFormFields;
            case PdfMutationOperation.ModifyAcroForm:
                return CanModifyAcroForm(preflight);
            case PdfMutationOperation.PrepareExternalSignature:
            case PdfMutationOperation.FinalizeExternalSignature:
            case PdfMutationOperation.EnrichLongTermValidation:
                return false;
            case PdfMutationOperation.ChangeEncryption:
                return CanChangeEncryption(preflight);
            case PdfMutationOperation.ExtractPages:
                return preflight.CanRewrite || CanExtractPagesViaNormalization(preflight, operation);
            case PdfMutationOperation.MergeDocuments:
                return CanMergeDocuments(preflight);
            case PdfMutationOperation.ModifyPageContent:
            case PdfMutationOperation.ModifyPageTree:
            case PdfMutationOperation.RotatePages:
            case PdfMutationOperation.ModifyPageAttributes:
                return CanRewriteAllowingAuthorizedEncryption(preflight, operation);
            case PdfMutationOperation.NormalizePageRotation:
                return preflight.CanRead && CanNormalizeObjectGraphSource(preflight, operation) && preflight.RewriteBlockers.All(blocker =>
                    blocker.Kind == PdfRewriteBlockerKind.Signatures && HasOnlyUnsignedSignatureFields(preflight.Probe.Security) ||
                    blocker.Kind == PdfRewriteBlockerKind.Encryption && CanUseAuthenticatedEncryptedRewrite(preflight, operation) ||
                    !IsFullRewriteBlockerForOperation(blocker.Kind, operation));
            case PdfMutationOperation.OrganizePages:
            case PdfMutationOperation.ImportPages:
                return CanReadForPageTransfer(preflight) && CanNormalizeObjectGraphSource(preflight, operation) && preflight.RewriteBlockers.All(blocker =>
                    blocker.Kind == PdfRewriteBlockerKind.Encryption && CanUseAuthenticatedEncryptedRewrite(preflight, operation) ||
                    !IsFullRewriteBlockerForOperation(blocker.Kind, operation));
            case PdfMutationOperation.Optimize:
                return CanOptimize(preflight);
            case PdfMutationOperation.Redact:
                return CanRedact(preflight);
            default:
                return preflight.CanRewrite;
        }
    }

    private static bool CanAppend(PdfAppendOnlyMutationReport report, PdfMutationOperation operation, bool finalizationReservationValidated) {
        switch (operation) {
            case PdfMutationOperation.UpdateMetadata:
            case PdfMutationOperation.SynchronizeMetadata:
                return report.CanAppendMetadata;
            case PdfMutationOperation.FillFormFields:
                return report.CanAppendFormFields;
            case PdfMutationOperation.PrepareExternalSignature:
                return report.CanPrepareExternalSignature;
            case PdfMutationOperation.FinalizeExternalSignature:
                return finalizationReservationValidated && report.Security.Signatures.Any(static signature => signature.HasUnsignedContentsPlaceholder);
            case PdfMutationOperation.EnrichLongTermValidation:
                return report.CanAppendLongTermValidation;
            case PdfMutationOperation.ModifyAnnotations:
                return report.CanAppendAnnotations;
            case PdfMutationOperation.RotatePages:
            case PdfMutationOperation.ModifyPageAttributes:
                return report.CanAppendPageAttributes;
            default:
                return false;
        }
    }

    private static bool BlocksActiveContentPreservingMutation(PdfDocumentPreflight preflight, PdfMutationOperation operation) {
        // A form-value revision appends field values and appearance streams only; existing actions stay
        // byte-for-byte in earlier revisions and none are added, so it preserves active content as found.
        if (operation != PdfMutationOperation.UpdateMetadata &&
            operation != PdfMutationOperation.SynchronizeMetadata) {
            return false;
        }
        return preflight.Probe.HasActiveContent || preflight.UncheckedDocumentInfo?.HasActiveContent == true;
    }

    private static bool IsFullRewriteImplemented(PdfMutationOperation operation) {
        return operation != PdfMutationOperation.PrepareExternalSignature &&
            operation != PdfMutationOperation.FinalizeExternalSignature &&
            operation != PdfMutationOperation.EnrichLongTermValidation;
    }

    private static bool IsAppendOnlyImplemented(PdfMutationOperation operation) {
        return operation == PdfMutationOperation.UpdateMetadata ||
            operation == PdfMutationOperation.SynchronizeMetadata ||
            operation == PdfMutationOperation.FillFormFields ||
            operation == PdfMutationOperation.PrepareExternalSignature ||
            operation == PdfMutationOperation.FinalizeExternalSignature ||
            operation == PdfMutationOperation.EnrichLongTermValidation ||
            operation == PdfMutationOperation.ModifyAnnotations ||
            operation == PdfMutationOperation.ModifyPageAttributes ||
            operation == PdfMutationOperation.RotatePages;
    }

    private static bool RequiresAppendOnlyByDefinition(PdfMutationOperation operation) =>
        operation == PdfMutationOperation.PrepareExternalSignature ||
        operation == PdfMutationOperation.FinalizeExternalSignature ||
        operation == PdfMutationOperation.EnrichLongTermValidation;

    private static bool RequiresAppendOnlyForOperation(PdfDocumentSecurityInfo security, PdfMutationOperation operation) {
        if ((security.HasSignatures && !((operation == PdfMutationOperation.ModifyAcroForm || operation == PdfMutationOperation.NormalizePageRotation) && HasOnlyUnsignedSignatureFields(security))) ||
            security.AcroFormAppendOnly ||
            security.HasDocMdpPermissions ||
            security.HasUsageRights) {
            return true;
        }

        return security.HasIncrementalUpdates && IsAppendOnlyImplemented(operation);
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfMutationStructure> GetAffectedStructures(PdfMutationOperation operation) {
        switch (operation) {
            case PdfMutationOperation.UpdateMetadata:
                return ReadOnly(PdfMutationStructure.InfoDictionary);
            case PdfMutationOperation.SynchronizeMetadata:
                return ReadOnly(PdfMutationStructure.InfoDictionary, PdfMutationStructure.XmpMetadata);
            case PdfMutationOperation.Sanitize:
                return ReadOnly(PdfMutationStructure.Catalog, PdfMutationStructure.ObjectGraph, PdfMutationStructure.ActiveContent, PdfMutationStructure.Annotations, PdfMutationStructure.Attachments, PdfMutationStructure.AcroForm);
            case PdfMutationOperation.ModifyJavaScript:
                return ReadOnly(PdfMutationStructure.Catalog, PdfMutationStructure.ActiveContent, PdfMutationStructure.ObjectGraph);
            case PdfMutationOperation.FillFormFields:
                return ReadOnly(PdfMutationStructure.AcroForm, PdfMutationStructure.AppearanceStreams, PdfMutationStructure.Annotations);
            case PdfMutationOperation.FlattenFormFields:
            case PdfMutationOperation.FillAndFlattenFormFields:
                return ReadOnly(PdfMutationStructure.AcroForm, PdfMutationStructure.AppearanceStreams, PdfMutationStructure.Annotations, PdfMutationStructure.PageContent, PdfMutationStructure.PageResources);
            case PdfMutationOperation.ModifyAcroForm:
                return ReadOnly(PdfMutationStructure.AcroForm, PdfMutationStructure.AppearanceStreams, PdfMutationStructure.Annotations, PdfMutationStructure.PageContent, PdfMutationStructure.PageResources, PdfMutationStructure.Catalog);
            case PdfMutationOperation.PrepareExternalSignature:
                return ReadOnly(PdfMutationStructure.Signatures, PdfMutationStructure.AcroForm, PdfMutationStructure.Catalog, PdfMutationStructure.ObjectGraph);
            case PdfMutationOperation.FinalizeExternalSignature:
                return ReadOnly(PdfMutationStructure.Signatures);
            case PdfMutationOperation.EnrichLongTermValidation:
                return ReadOnly(PdfMutationStructure.Signatures, PdfMutationStructure.Catalog, PdfMutationStructure.ObjectGraph);
            case PdfMutationOperation.ModifyPageTree:
            case PdfMutationOperation.ExtractPages:
                return ReadOnly(PdfMutationStructure.PageTree, PdfMutationStructure.PageResources, PdfMutationStructure.Navigation, PdfMutationStructure.Catalog);
            case PdfMutationOperation.OrganizePages:
            case PdfMutationOperation.ImportPages:
                return ReadOnly(PdfMutationStructure.PageTree, PdfMutationStructure.PageResources, PdfMutationStructure.TaggedContent,
                    PdfMutationStructure.Navigation, PdfMutationStructure.Catalog, PdfMutationStructure.AcroForm, PdfMutationStructure.Annotations);
            case PdfMutationOperation.RotatePages:
            case PdfMutationOperation.ModifyPageAttributes:
                return ReadOnly(PdfMutationStructure.PageAttributes);
            case PdfMutationOperation.NormalizePageRotation:
                return ReadOnly(PdfMutationStructure.PageAttributes, PdfMutationStructure.PageContent,
                    PdfMutationStructure.PageResources, PdfMutationStructure.Annotations, PdfMutationStructure.AppearanceStreams, PdfMutationStructure.Navigation,
                    PdfMutationStructure.TaggedContent);
            case PdfMutationOperation.MergeDocuments:
                return ReadOnly(PdfMutationStructure.PageTree, PdfMutationStructure.PageResources, PdfMutationStructure.Navigation, PdfMutationStructure.Catalog, PdfMutationStructure.AcroForm, PdfMutationStructure.Annotations, PdfMutationStructure.Attachments);
            case PdfMutationOperation.ModifyPageContent:
                return ReadOnly(PdfMutationStructure.PageContent, PdfMutationStructure.PageResources);
            case PdfMutationOperation.ModifyCatalog:
                return ReadOnly(PdfMutationStructure.Catalog, PdfMutationStructure.Navigation);
            case PdfMutationOperation.ModifyAnnotations:
                return ReadOnly(PdfMutationStructure.Annotations, PdfMutationStructure.AppearanceStreams, PdfMutationStructure.PageResources);
            case PdfMutationOperation.ModifyAttachments:
                return ReadOnly(PdfMutationStructure.Attachments, PdfMutationStructure.Catalog, PdfMutationStructure.ObjectGraph);
            case PdfMutationOperation.ChangeEncryption:
                return ReadOnly(PdfMutationStructure.Encryption, PdfMutationStructure.ObjectGraph);
            case PdfMutationOperation.Optimize:
                return ReadOnly(PdfMutationStructure.ObjectGraph, PdfMutationStructure.Catalog, PdfMutationStructure.PageResources);
            case PdfMutationOperation.Redact:
                return ReadOnly(PdfMutationStructure.PageContent, PdfMutationStructure.PageResources, PdfMutationStructure.Annotations, PdfMutationStructure.TaggedContent, PdfMutationStructure.InfoDictionary, PdfMutationStructure.XmpMetadata, PdfMutationStructure.Attachments);
            default:
                throw new ArgumentOutOfRangeException(nameof(operation), operation, "Unsupported PDF mutation operation.");
        }
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfMutationPermissionCheck> GetPermissionChecks(PdfMutationOperation operation, PdfMutationExecutionMode mode) {
        var permissions = new List<PdfMutationPermissionCheck> { PdfMutationPermissionCheck.ReadDocument };
        switch (operation) {
            case PdfMutationOperation.FillFormFields:
            case PdfMutationOperation.FlattenFormFields:
            case PdfMutationOperation.FillAndFlattenFormFields:
                Add(permissions, PdfMutationPermissionCheck.FillForms);
                Add(permissions, PdfMutationPermissionCheck.DocMdp);
                Add(permissions, PdfMutationPermissionCheck.FieldMdp);
                break;
            case PdfMutationOperation.ModifyAcroForm:
                Add(permissions, PdfMutationPermissionCheck.ModifyDocument);
                Add(permissions, PdfMutationPermissionCheck.ModifyAnnotations);
                Add(permissions, PdfMutationPermissionCheck.DocMdp);
                Add(permissions, PdfMutationPermissionCheck.FieldMdp);
                break;
            case PdfMutationOperation.ModifyPageTree:
            case PdfMutationOperation.RotatePages:
            case PdfMutationOperation.OrganizePages:
                Add(permissions, PdfMutationPermissionCheck.AssembleDocument);
                Add(permissions, PdfMutationPermissionCheck.DocMdp);
                break;
            case PdfMutationOperation.ExtractPages:
            case PdfMutationOperation.MergeDocuments:
            case PdfMutationOperation.ImportPages:
                Add(permissions, PdfMutationPermissionCheck.CopyContents);
                Add(permissions, PdfMutationPermissionCheck.AssembleDocument);
                Add(permissions, PdfMutationPermissionCheck.DocMdp);
                break;
            case PdfMutationOperation.ModifyAnnotations:
                Add(permissions, PdfMutationPermissionCheck.ModifyAnnotations);
                Add(permissions, PdfMutationPermissionCheck.DocMdp);
                break;
            case PdfMutationOperation.ChangeEncryption:
                Add(permissions, PdfMutationPermissionCheck.OwnerAuthorization);
                break;
            case PdfMutationOperation.FinalizeExternalSignature:
                Add(permissions, PdfMutationPermissionCheck.FillSignatureContentsReservation);
                break;
            default:
                Add(permissions, PdfMutationPermissionCheck.ModifyDocument);
                if (operation != PdfMutationOperation.Optimize) {
                    Add(permissions, PdfMutationPermissionCheck.DocMdp);
                }
                break;
        }

        if ((mode == PdfMutationExecutionMode.AppendOnly && operation != PdfMutationOperation.FinalizeExternalSignature) ||
            operation == PdfMutationOperation.PrepareExternalSignature) {
            Add(permissions, PdfMutationPermissionCheck.AppendRevision);
        }

        return permissions.AsReadOnly();
    }

    private static IReadOnlyList<PdfMutationProof> GetRequiredProofs(
        PdfMutationOperation operation,
        PdfMutationExecutionMode mode,
        PdfDocumentSecurityInfo security,
        bool hasCompressedRedactionStructures) {
        if (mode == PdfMutationExecutionMode.Blocked) {
            return Array.Empty<PdfMutationProof>();
        }

        if (operation == PdfMutationOperation.FinalizeExternalSignature) {
            return ReadOnly(
                PdfMutationProof.ReadableOutput,
                PdfMutationProof.ReservedSignatureContentsPatch,
                PdfMutationProof.SignatureByteRanges);
        }

        var proofs = new List<PdfMutationProof> { PdfMutationProof.ReadableOutput };
        if (mode == PdfMutationExecutionMode.FullRewrite) {
            Add(proofs, PdfMutationProof.RewritePreservation);
        } else {
            Add(proofs, PdfMutationProof.BytePrefixPreservation);
            Add(proofs, PdfMutationProof.RevisionChain);
            if (security.HasSignatures || security.HasDocMdpPermissions) {
                Add(proofs, PdfMutationProof.SignatureByteRanges);
                Add(proofs, PdfMutationProof.SignaturePermissions);
            }
        }

        switch (operation) {
            case PdfMutationOperation.UpdateMetadata:
            case PdfMutationOperation.SynchronizeMetadata:
                Add(proofs, PdfMutationProof.MetadataReadback);
                break;
            case PdfMutationOperation.FillFormFields:
                Add(proofs, PdfMutationProof.FormFieldReadback);
                Add(proofs, PdfMutationProof.VisualRendering);
                break;
            case PdfMutationOperation.FlattenFormFields:
            case PdfMutationOperation.FillAndFlattenFormFields:
                Add(proofs, PdfMutationProof.FormFieldReadback);
                Add(proofs, PdfMutationProof.VisualRendering);
                break;
            case PdfMutationOperation.ModifyAcroForm:
                Add(proofs, PdfMutationProof.FormFieldReadback);
                Add(proofs, PdfMutationProof.PageStructureReadback);
                Add(proofs, PdfMutationProof.VisualRendering);
                break;
            case PdfMutationOperation.PrepareExternalSignature:
                Add(proofs, PdfMutationProof.SignatureByteRanges);
                Add(proofs, PdfMutationProof.SignaturePermissions);
                break;
            case PdfMutationOperation.EnrichLongTermValidation:
                Add(proofs, PdfMutationProof.SignatureByteRanges);
                Add(proofs, PdfMutationProof.SignaturePermissions);
                Add(proofs, PdfMutationProof.LongTermValidationReadback);
                break;
            case PdfMutationOperation.ModifyPageTree:
            case PdfMutationOperation.ExtractPages:
                Add(proofs, PdfMutationProof.PageStructureReadback);
                break;
            case PdfMutationOperation.OrganizePages:
            case PdfMutationOperation.ImportPages:
                Add(proofs, PdfMutationProof.PageStructureReadback);
                Add(proofs, PdfMutationProof.TaggedStructureReadback);
                Add(proofs, PdfMutationProof.FormFieldReadback);
                Add(proofs, PdfMutationProof.AnnotationReadback);
                break;
            case PdfMutationOperation.RotatePages:
            case PdfMutationOperation.ModifyPageAttributes:
                Add(proofs, PdfMutationProof.PageStructureReadback);
                Add(proofs, PdfMutationProof.VisualRendering);
                break;
            case PdfMutationOperation.NormalizePageRotation:
                Add(proofs, PdfMutationProof.PageStructureReadback);
                Add(proofs, PdfMutationProof.AnnotationReadback);
                Add(proofs, PdfMutationProof.FormFieldReadback);
                Add(proofs, PdfMutationProof.VisualRendering);
                break;
            case PdfMutationOperation.MergeDocuments:
                Add(proofs, PdfMutationProof.TaggedStructureReadback);
                Add(proofs, PdfMutationProof.PageStructureReadback);
                Add(proofs, PdfMutationProof.FormFieldReadback);
                Add(proofs, PdfMutationProof.AttachmentReadback);
                break;
            case PdfMutationOperation.ModifyPageContent:
                Add(proofs, PdfMutationProof.VisualRendering);
                break;
            case PdfMutationOperation.ModifyAnnotations:
                Add(proofs, PdfMutationProof.AnnotationReadback);
                Add(proofs, PdfMutationProof.VisualRendering);
                break;
            case PdfMutationOperation.ModifyAttachments:
                Add(proofs, PdfMutationProof.AttachmentReadback);
                break;
            case PdfMutationOperation.ChangeEncryption:
                Add(proofs, PdfMutationProof.EncryptionRoundTrip);
                break;
            case PdfMutationOperation.Redact:
                if (hasCompressedRedactionStructures) {
                    Add(proofs, PdfMutationProof.PageStructureReadback);
                    Add(proofs, PdfMutationProof.TaggedStructureReadback);
                    Add(proofs, PdfMutationProof.FormFieldReadback);
                    Add(proofs, PdfMutationProof.AnnotationReadback);
                    Add(proofs, PdfMutationProof.AttachmentReadback);
                }
                Add(proofs, PdfMutationProof.RedactionResidue);
                Add(proofs, PdfMutationProof.VisualRendering);
                break;
            case PdfMutationOperation.Sanitize:
                Add(proofs, PdfMutationProof.SanitizationReadback);
                break;
            case PdfMutationOperation.ModifyJavaScript:
                Add(proofs, PdfMutationProof.JavaScriptReadback);
                break;
        }

        return proofs.AsReadOnly();
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<string> GetBlockerCodes(
        PdfDocumentPreflight preflight,
        PdfAppendOnlyMutationReport appendOnly,
        PdfMutationOperation operation,
        bool fullRewriteImplemented,
        bool appendOnlyImplemented,
        PdfDocumentSecurityInfo security,
        bool certificationRequiresFirstSignature) {
        var blockers = new List<string>();
        if (!preflight.CanRead) {
            for (int i = 0; i < preflight.ReadBlockers.Count; i++) {
                Add(blockers, "Read." + preflight.ReadBlockers[i].Kind);
            }
        }

        if (!fullRewriteImplemented) {
            Add(blockers, "FullRewrite.NotImplemented." + operation);
        } else if (operation == PdfMutationOperation.ChangeEncryption) {
            if (security.HasEncryption && !security.HasOwnerAuthorization) {
                Add(blockers, "FullRewrite.Encryption.OwnerAuthorizationRequired");
            }

            if (security.HasSignatures) {
                Add(blockers, "FullRewrite.SignaturePreservation");
            }

            if (security.HasDocMdpPermissions) {
                Add(blockers, "FullRewrite.DocMdpPreservation");
            }

            if (security.HasUsageRights) {
                Add(blockers, "FullRewrite.UsageRightsPreservation");
            }
        } else {
            for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
                if (preflight.RewriteBlockers[i].Kind == PdfRewriteBlockerKind.Encryption &&
                    CanUseAuthenticatedEncryptedRewrite(preflight, operation)) {
                    continue;
                }

                if (IsFullRewriteBlockerForOperation(preflight.RewriteBlockers[i].Kind, operation)) {
                    Add(blockers, "FullRewrite." + preflight.RewriteBlockers[i].Kind);
                }
            }

            if (security.HasDocMdpPermissions) Add(blockers, "FullRewrite.DocMdpPreservation");
            if (security.HasUsageRights) Add(blockers, "FullRewrite.UsageRightsPreservation");
            if ((operation == PdfMutationOperation.ImportPages || operation == PdfMutationOperation.OrganizePages ||
                operation == PdfMutationOperation.ExtractPages || operation == PdfMutationOperation.NormalizePageRotation) &&
                preflight.UncheckedDocumentInfo?.AcroFormXfa is not null) Add(blockers, "FullRewrite.XfaPageOwnership");
            if (RequiresAppendOnlyForOperation(security, operation)) {
                Add(blockers, "FullRewrite.AppendOnlyRequired");
            }
        }

        if (!appendOnlyImplemented) {
            Add(blockers, "AppendOnly.NotImplemented." + operation);
        } else {
            if (certificationRequiresFirstSignature) {
                Add(blockers, "AppendOnly.CertificationRequiresFirstSignature");
            }


            if (operation == PdfMutationOperation.EnrichLongTermValidation && !security.HasSignatures) {
                Add(blockers, "AppendOnly.Unsigned");
            }

            for (int i = 0; i < appendOnly.Blockers.Count; i++) {
                Add(blockers, "AppendOnly." + appendOnly.Blockers[i]);
            }

            string appendAction = GetAppendAction(operation);
            if (!appendOnly.SupportedActions.Contains(appendAction, StringComparer.Ordinal)) {
                Add(blockers, "AppendOnly.ActionBlocked." + appendAction);
            }
        }

        if (blockers.Count == 0) {
            Add(blockers, "Mutation.NoProvenExecutionPath");
        }

        return blockers.AsReadOnly();
    }

    /// <summary>
    /// A page-attribute update leaves nothing outdated behind, so files with cross-reference or object streams keep
    /// their original bytes. Other edits rewrite such files, which also removes the replaced content.
    /// </summary>
    private static bool AppendsBesideCompactObjects(PdfDocumentSecurityInfo security, PdfMutationOperation operation) =>
        operation is PdfMutationOperation.ModifyPageAttributes or PdfMutationOperation.RotatePages &&
        (security.HasXrefStreams || security.HasObjectStreams);

    private static bool HasExistingSignedRevision(PdfDocumentSecurityInfo security) =>
        security.SignatureValueCount > 0 ||
        security.HasByteRange ||
        security.HasDocMdpPermissions;

    private static IReadOnlyList<string> GetWarnings(
        PdfDocumentPreflight preflight,
        PdfAppendOnlyMutationReport appendOnly,
        PdfMutationOperation operation,
        PdfMutationExecutionMode mode,
        PdfDocumentSecurityInfo security) {
        var warnings = new List<string>();
        if (mode == PdfMutationExecutionMode.AppendOnly) {
            for (int i = 0; i < appendOnly.Warnings.Count; i++) {
                Add(warnings, "AppendOnly." + appendOnly.Warnings[i]);
            }
        }

        if (preflight.Probe.HasActiveContent || preflight.UncheckedDocumentInfo?.HasActiveContent == true) {
            Add(warnings, "Input.ActiveContentPreserved");
        }

        if (security.HasDocumentSecurityStore) {
            Add(warnings, "Input.DocumentSecurityStorePresent");
        }

        if (operation == PdfMutationOperation.FillFormFields &&
            mode != PdfMutationExecutionMode.Blocked &&
            preflight.UncheckedDocumentInfo?.AcroFormXfa is not null) {
            Add(warnings, "Input.XfaDataNotSynchronized");
        }

        if (mode == PdfMutationExecutionMode.FullRewrite && security.HasIncrementalUpdates) {
            Add(warnings, "Input.RevisionHistoryWillBeNormalized");
        }
        if (mode == PdfMutationExecutionMode.FullRewrite && (operation == PdfMutationOperation.Redact
            ? preflight.HasCompressedRedactionStructures : security.HasXrefStreams || security.HasObjectStreams)) {
            Add(warnings, "Input.CrossReferenceAndObjectStreamsWillBeNormalized");
        }

        if (mode != PdfMutationExecutionMode.Blocked && preflight.PermissionRestrictionsIgnored) {
            Add(warnings, "Input.PermissionRestrictionsIgnored");
        }

        return warnings.Count == 0 ? Array.Empty<string>() : warnings.AsReadOnly();
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<string> GetDiagnostics(
        PdfDocumentPreflight preflight,
        PdfAppendOnlyMutationReport appendOnly,
        PdfMutationOperation operation,
        PdfMutationExecutionMode mode,
        IReadOnlyList<string> blockers,
        bool fullRewriteCapability,
        bool appendOnlyAvailable,
        PdfDocumentSecurityInfo security) {
        var diagnostics = new List<string>();
        if (mode == PdfMutationExecutionMode.FullRewrite) {
            Add(diagnostics, operation + " can use a full rewrite for this PDF; rewrite-preservation proof is required.");
            if (operation == PdfMutationOperation.OrganizePages || operation == PdfMutationOperation.ImportPages)
                Add(diagnostics, "The catalog-preserving writer updates page membership and tagged structure ownership; source collisions and unsupported ownership still require writer validation.");
            if (operation == PdfMutationOperation.ImportPages)
                Add(diagnostics, "Import preserves the target's document metadata and color policy. It does not establish PDF/A or PDF/UA conformance or supply missing font embedding; validate the combined artifact against its required profile.");
        } else if (mode == PdfMutationExecutionMode.AppendOnly) {
            if (operation == PdfMutationOperation.FinalizeExternalSignature) {
                Add(diagnostics, operation + " will fill the prepared signature contents reservation without changing file length or signed byte ranges.");
            } else {
                string reason = RequiresAppendOnlyForOperation(security, operation)
                    ? "the input requires prior bytes and revisions to be preserved"
                    : AppendsBesideCompactObjects(security, operation)
                        ? "the input cross-reference or object streams can stay unchanged"
                    : fullRewriteCapability
                        ? "append-only mutation is the safer available path"
                        : "full rewrite is blocked for this document structure";
                Add(diagnostics, operation + " will use an append-only revision because " + reason + ".");
                if (operation is PdfMutationOperation.ModifyPageAttributes or PdfMutationOperation.RotatePages) {
                    Add(diagnostics, "Only selected page dictionaries are appended; page membership, content, resources, and tagged structure are preserved.");
                }
            }
        } else {
            Add(diagnostics, operation + " is blocked because neither a proven full rewrite nor append-only path is available.");
            for (int i = 0; i < blockers.Count; i++) {
                Add(diagnostics, "Mutation blocker: " + blockers[i] + ".");
            }

            if (blockers.Contains("FullRewrite.XfaPageOwnership"))
                Add(diagnostics, "Page rewrites cannot preserve XFA page ownership. Flatten or remove XFA before changing pages.");
            if (!fullRewriteCapability) {
                for (int i = 0; i < preflight.Diagnostics.Count; i++) {
                    string diagnostic = preflight.Diagnostics[i];
                    if (preflight.RewriteBlockers.Any(blocker => blocker.Message == diagnostic &&
                        !IsFullRewriteBlockerForOperation(blocker.Kind, operation))) continue;
                    Add(diagnostics, diagnostic);
                }
            }

            if (!appendOnlyAvailable) {
                for (int i = 0; i < appendOnly.Blockers.Count; i++) {
                    Add(diagnostics, "Append-only blocker: " + appendOnly.Blockers[i] + ".");
                }
            }
        }

        return diagnostics.AsReadOnly();
    }

    private static string GetAppendAction(PdfMutationOperation operation) {
        switch (operation) {
            case PdfMutationOperation.UpdateMetadata:
            case PdfMutationOperation.SynchronizeMetadata:
                return "Metadata";
            case PdfMutationOperation.FillFormFields:
                return "FormFill";
            case PdfMutationOperation.PrepareExternalSignature:
                return "SignaturePrepare";
            case PdfMutationOperation.FinalizeExternalSignature:
                return "SignatureFinalize";
            case PdfMutationOperation.EnrichLongTermValidation:
                return "LongTermValidation";
            case PdfMutationOperation.ModifyAnnotations:
                return "Annotations";
            case PdfMutationOperation.ModifyPageTree:
                return "PageTree";
            case PdfMutationOperation.RotatePages:
            case PdfMutationOperation.ModifyPageAttributes:
                return "PageAttributes";
            case PdfMutationOperation.ModifyAttachments:
                return "Attachments";
            default:
                return operation.ToString();
        }
    }

    private static string[] NormalizeFieldNames(IEnumerable<string>? fieldNames) {
        if (fieldNames is null) {
            return Array.Empty<string>();
        }

        return fieldNames
            .Where(static fieldName => !string.IsNullOrWhiteSpace(fieldName))
            .Distinct(StringComparer.Ordinal)
            .ToArray();
    }

    private static bool CanExtractPagesViaNormalization(PdfDocumentPreflight preflight, PdfMutationOperation operation) {
        if (operation != PdfMutationOperation.ExtractPages || !CanReadForPageTransfer(preflight)) {
            return false;
        }

        PdfDocumentSecurityInfo security = preflight.Probe.Security;
        // Structures the subset catalog writer cannot rebuild (outlines, tags, forms, actions, name trees and other
        // catalog extensions) move to the catalog-preserving page organizer, which keeps them and prunes only
        // navigation into pages that are not extracted.
        if (preflight.RewriteBlockers.Any(static blocker => blocker.Kind != PdfRewriteBlockerKind.Encryption))
            return CanFullRewrite(preflight, PdfMutationOperation.OrganizePages) &&
                PdfPermissionAuthorization.CanMutate(security, preflight.PermissionPolicy, operation);

        return PdfPermissionAuthorization.CanMutate(security, preflight.PermissionPolicy, operation);
    }

    private static bool CanChangeEncryption(PdfDocumentPreflight preflight) {
        if (!preflight.CanRead) {
            return false;
        }

        PdfDocumentSecurityInfo security = preflight.Probe.Security;
        if (security.HasSignatures || security.HasDocMdpPermissions || security.HasUsageRights) {
            return false;
        }

        return !security.HasEncryption || security.HasOwnerAuthorization;
    }

    private static bool CanMergeDocuments(PdfDocumentPreflight preflight) {
        if (!CanReadForPageTransfer(preflight)) return false;
        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            PdfRewriteBlockerKind blocker = preflight.RewriteBlockers[i].Kind;
            if (blocker == PdfRewriteBlockerKind.Encryption &&
                PdfPermissionAuthorization.CanMutate(preflight.Probe.Security, preflight.PermissionPolicy, PdfMutationOperation.MergeDocuments)) {
                continue;
            }

            if (IsFullRewriteBlockerForOperation(blocker, PdfMutationOperation.MergeDocuments)) return false;
        }
        return true;
    }

    internal static bool CanTransferUnchangedPages(PdfDocumentPreflight preflight) {
        Guard.NotNull(preflight, nameof(preflight));
        return CanExtractPagesViaNormalization(preflight, PdfMutationOperation.ExtractPages) ||
            CanMergeDocuments(preflight);
    }

    private static bool CanReadForPageTransfer(PdfDocumentPreflight preflight) {
        if (preflight.CanRead) return true;
        if (preflight.UncheckedDocumentInfo is not { PageCount: > 0 } || preflight.ReadBlockers.Count == 0) {
            return false;
        }

        for (int i = 0; i < preflight.ReadBlockers.Count; i++) {
            PdfReadBlockerKind blocker = preflight.ReadBlockers[i].Kind;
            if (blocker != PdfReadBlockerKind.UnsupportedContentStreamFilter &&
                blocker != PdfReadBlockerKind.ContentStreamDecodeFailure) {
                return false;
            }
        }

        return true;
    }

    private static bool CanModifyAcroForm(PdfDocumentPreflight preflight) {
        if (!preflight.CanRead) return false;
        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            if (preflight.RewriteBlockers[i].Kind == PdfRewriteBlockerKind.Signatures && HasOnlyUnsignedSignatureFields(preflight.Probe.Security)) continue;
            if (preflight.RewriteBlockers[i].Kind == PdfRewriteBlockerKind.Encryption &&
                CanUseAuthenticatedEncryptedRewrite(preflight, PdfMutationOperation.ModifyAcroForm)) continue;
            if (preflight.RewriteBlockers[i].Kind == PdfRewriteBlockerKind.ActiveContent && HasOnlyFormActiveContent(preflight.UncheckedDocumentInfo)) continue;
            if (IsFullRewriteBlockerForOperation(preflight.RewriteBlockers[i].Kind, PdfMutationOperation.ModifyAcroForm)) return false;
        }
        return true;
    }

    private static bool HasOnlyFormActiveContent(PdfDocumentInfo? info) {
        return info is not null &&
            info.AcroFormXfa is null &&
            info.HasOnlyFormOwnedActiveContent;
    }

    private static bool CanOptimize(PdfDocumentPreflight preflight) {
        if (!preflight.CanRead) return false;
        PdfDocumentSecurityInfo security = preflight.Probe.Security;
        if (security.HasEncryption || security.HasSignatures || security.HasDocMdpPermissions || security.HasUsageRights) return false;
        return !preflight.RewriteBlockers.Any(static blocker => blocker.Kind == PdfRewriteBlockerKind.InvalidObjectReferences);
    }

    private static bool CanRedact(PdfDocumentPreflight preflight) {
        if (!preflight.CanRead) return false;
        PdfDocumentSecurityInfo security = preflight.Probe.Security;
        if (security.HasSignatures || security.HasDocMdpPermissions || security.HasUsageRights) return false;
        if (!preflight.CanNormalizeRedactionObjectGraph) return false;
        if (!preflight.CanPreserveRedactionNavigation) return false;
        if (security.HasEncryption && !CanUseAuthenticatedEncryptedRewrite(preflight, PdfMutationOperation.Redact)) return false;
        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            PdfRewriteBlockerKind kind = preflight.RewriteBlockers[i].Kind;
            if (kind == PdfRewriteBlockerKind.Encryption) continue;
            if (kind is PdfRewriteBlockerKind.Outlines or PdfRewriteBlockerKind.OpenActions or PdfRewriteBlockerKind.ActiveContent) continue;
            if (kind == PdfRewriteBlockerKind.Forms || kind == PdfRewriteBlockerKind.TaggedContent || kind == PdfRewriteBlockerKind.XmpMetadata || kind == PdfRewriteBlockerKind.OptionalContent || kind == PdfRewriteBlockerKind.EmbeddedFiles) continue;
            return false;
        }
        return true;
    }

    private static bool HasOnlyUnsignedSignatureFields(PdfDocumentSecurityInfo security) =>
        security.SignatureFieldCount > 0 &&
        security.SignatureValueCount == 0 &&
        !security.HasByteRange &&
        !security.HasDocMdpPermissions;

    private static bool CanFullRewriteUnsignedSignatureFields(PdfDocumentSecurityInfo security) =>
        HasOnlyUnsignedSignatureFields(security) &&
        !security.HasEncryption &&
        !security.HasUsageRights;

    private static bool CanNormalizeObjectGraphSource(PdfDocumentPreflight preflight, PdfMutationOperation operation) {
        PdfDocumentSecurityInfo security = preflight.Probe.Security;
        return (!security.HasEncryption || PdfPermissionAuthorization.CanMutate(security, preflight.PermissionPolicy, operation)) &&
        (!security.HasSignatures || operation == PdfMutationOperation.NormalizePageRotation && HasOnlyUnsignedSignatureFields(security)) &&
        !security.HasDocMdpPermissions &&
        !security.HasUsageRights &&
        preflight.UncheckedDocumentInfo?.AcroFormXfa is null;
    }

    private static bool CanUseAuthenticatedEncryptedRewrite(PdfDocumentPreflight preflight, PdfMutationOperation operation) {
        PdfDocumentSecurityInfo security = preflight.Probe.Security;
        if (!security.HasEncryption || security.HasSignatures &&
            !(operation == PdfMutationOperation.NormalizePageRotation && HasOnlyUnsignedSignatureFields(security)) ||
            security.HasDocMdpPermissions || security.HasUsageRights) {
            return false;
        }

        if (operation != PdfMutationOperation.MergeDocuments &&
            operation != PdfMutationOperation.ExtractPages &&
            operation != PdfMutationOperation.ModifyPageContent &&
            operation != PdfMutationOperation.ModifyPageTree &&
            operation != PdfMutationOperation.ModifyPageAttributes &&
            operation != PdfMutationOperation.RotatePages &&
            operation != PdfMutationOperation.NormalizePageRotation &&
            operation != PdfMutationOperation.OrganizePages &&
            operation != PdfMutationOperation.ImportPages &&
            operation != PdfMutationOperation.UpdateMetadata &&
            operation != PdfMutationOperation.SynchronizeMetadata &&
            operation != PdfMutationOperation.Sanitize &&
            operation != PdfMutationOperation.FillFormFields &&
            operation != PdfMutationOperation.FlattenFormFields &&
            operation != PdfMutationOperation.FillAndFlattenFormFields &&
            operation != PdfMutationOperation.ModifyAcroForm &&
            operation != PdfMutationOperation.Redact) {
            return false;
        }

        if ((operation == PdfMutationOperation.FillFormFields ||
             operation == PdfMutationOperation.FlattenFormFields ||
             operation == PdfMutationOperation.FillAndFlattenFormFields)) {
            return PdfPermissionAuthorization.CanRewriteFormFields(
                security,
                preflight.PermissionPolicy,
                operation);
        }

        return PdfPermissionAuthorization.CanMutate(security, preflight.PermissionPolicy, operation);
    }

    private static bool CanRewriteAllowingAuthorizedEncryption(PdfDocumentPreflight preflight, PdfMutationOperation operation) {
        if (!preflight.CanRead) {
            return false;
        }

        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            PdfRewriteBlockerKind blocker = preflight.RewriteBlockers[i].Kind;
            if (blocker == PdfRewriteBlockerKind.Encryption && CanUseAuthenticatedEncryptedRewrite(preflight, operation)) {
                continue;
            }

            return false;
        }

        return true;
    }

    private static bool CanSynchronizeMetadata(PdfDocumentPreflight preflight) {
        if (!preflight.CanRead) {
            return false;
        }

        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            PdfRewriteBlockerKind blocker = preflight.RewriteBlockers[i].Kind;
            if (blocker == PdfRewriteBlockerKind.Encryption &&
                CanUseAuthenticatedEncryptedRewrite(preflight, PdfMutationOperation.SynchronizeMetadata)) {
                continue;
            }

            if (IsFullRewriteBlockerForOperation(blocker, PdfMutationOperation.SynchronizeMetadata)) {
                return false;
            }
        }

        return true;
    }

    internal static bool IsFullRewriteBlockerForOperation(PdfRewriteBlockerKind blocker, PdfMutationOperation operation) {
        // These writers retain the catalog-rooted graph and maintain their affected owners explicitly. Page extraction
        // uses the same writer for any structure its subset catalog cannot rebuild.
        if (operation == PdfMutationOperation.NormalizePageRotation || operation == PdfMutationOperation.OrganizePages ||
            operation == PdfMutationOperation.ImportPages || operation == PdfMutationOperation.ExtractPages) {
            return blocker == PdfRewriteBlockerKind.Signatures || blocker == PdfRewriteBlockerKind.Encryption ||
                blocker == PdfRewriteBlockerKind.InvalidObjectReferences || blocker == PdfRewriteBlockerKind.IncompleteObjectGraph;
        }
        if (operation == PdfMutationOperation.SynchronizeMetadata) {
            return blocker != PdfRewriteBlockerKind.XmpMetadata;
        }

        if (operation == PdfMutationOperation.Sanitize) {
            return blocker != PdfRewriteBlockerKind.ActiveContent &&
                blocker != PdfRewriteBlockerKind.EmbeddedFiles &&
                blocker != PdfRewriteBlockerKind.CatalogNameTrees &&
                blocker != PdfRewriteBlockerKind.CatalogUri &&
                blocker != PdfRewriteBlockerKind.OpenActions &&
                blocker != PdfRewriteBlockerKind.Forms &&
                // The sanitizer prunes structure references to the annotations it removes, and the preservation proof
                // compares the rest of the structure tree exactly.
                blocker != PdfRewriteBlockerKind.TaggedContent;
        }

        if (operation == PdfMutationOperation.ModifyAttachments) {
            // Attachment editors keep structure-element associations and prune structure references
            // to the file attachment annotations they remove.
            return blocker != PdfRewriteBlockerKind.EmbeddedFiles &&
                blocker != PdfRewriteBlockerKind.CatalogNameTrees &&
                blocker != PdfRewriteBlockerKind.TaggedContent;
        }

        if (operation == PdfMutationOperation.ModifyJavaScript) {
            return blocker != PdfRewriteBlockerKind.ActiveContent &&
                blocker != PdfRewriteBlockerKind.CatalogNameTrees;
        }

        if (operation == PdfMutationOperation.MergeDocuments) {
            return blocker != PdfRewriteBlockerKind.Forms && blocker != PdfRewriteBlockerKind.TaggedContent;
        }

        if (operation == PdfMutationOperation.ModifyAcroForm) {
            return blocker != PdfRewriteBlockerKind.Forms;
        }

        if (operation == PdfMutationOperation.FillFormFields ||
            operation == PdfMutationOperation.FlattenFormFields ||
            operation == PdfMutationOperation.FillAndFlattenFormFields) {
            return blocker != PdfRewriteBlockerKind.Forms &&
                blocker != PdfRewriteBlockerKind.CatalogNameTrees &&
                !((operation == PdfMutationOperation.FlattenFormFields ||
                    operation == PdfMutationOperation.FillAndFlattenFormFields) &&
                    blocker == PdfRewriteBlockerKind.TaggedContent);
        }

        return true;
    }

    private static bool CanSanitize(PdfDocumentPreflight preflight) {
        if (!preflight.CanRead) {
            return false;
        }

        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            PdfRewriteBlockerKind blocker = preflight.RewriteBlockers[i].Kind;
            if (blocker == PdfRewriteBlockerKind.Forms &&
                preflight.UncheckedDocumentInfo?.AcroFormXfa is not null) {
                return false;
            }
            if (blocker == PdfRewriteBlockerKind.Encryption &&
                CanUseAuthenticatedEncryptedRewrite(preflight, PdfMutationOperation.Sanitize)) {
                continue;
            }

            if (IsFullRewriteBlockerForOperation(blocker, PdfMutationOperation.Sanitize)) {
                return false;
            }
        }

        return true;
    }

    private static bool CanModifyAttachments(PdfDocumentPreflight preflight) {
        if (!preflight.CanRead) return false;
        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            if (IsFullRewriteBlockerForOperation(preflight.RewriteBlockers[i].Kind, PdfMutationOperation.ModifyAttachments)) return false;
        }
        return true;
    }

    private static bool CanModifyJavaScript(PdfDocumentPreflight preflight) {
        if (!preflight.CanRead) return false;
        for (int i = 0; i < preflight.RewriteBlockers.Count; i++) {
            PdfRewriteBlockerKind blocker = preflight.RewriteBlockers[i].Kind;
            if (IsFullRewriteBlockerForOperation(blocker, PdfMutationOperation.ModifyJavaScript)) return false;
        }
        return true;
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfMutationCapabilityRecord> BuildCapabilityRecords(
        PdfMutationOperation operation,
        IReadOnlyList<PdfMutationStructure> structures,
        bool fullRewriteImplemented,
        bool appendOnlyImplemented,
        bool fullRewriteAvailable,
        bool appendOnlyAvailable,
        IReadOnlyList<PdfMutationPermissionCheck> permissions,
        IReadOnlyList<PdfMutationProof> proofs,
        IReadOnlyList<string> blockers) {
        var grouped = new Dictionary<PdfMutationCapabilityKind, List<PdfMutationStructure>>();
        for (int i = 0; i < structures.Count; i++) {
            PdfMutationCapabilityKind kind = GetCapabilityKind(operation, structures[i]);
            if (!grouped.TryGetValue(kind, out List<PdfMutationStructure>? values)) {
                values = new List<PdfMutationStructure>();
                grouped.Add(kind, values);
            }

            Add(values, structures[i]);
        }

        var records = new List<PdfMutationCapabilityRecord>();
        foreach (KeyValuePair<PdfMutationCapabilityKind, List<PdfMutationStructure>> group in grouped.OrderBy(static item => item.Key)) {
            records.Add(new PdfMutationCapabilityRecord(
                group.Key,
                group.Value.AsReadOnly(),
                fullRewriteImplemented,
                appendOnlyImplemented,
                fullRewriteAvailable,
                appendOnlyAvailable,
                permissions,
                proofs,
                blockers));
        }

        return records.AsReadOnly();
    }

    private static PdfMutationCapabilityKind GetCapabilityKind(PdfMutationOperation operation, PdfMutationStructure structure) {
        switch (structure) {
            case PdfMutationStructure.PageTree:
                return PdfMutationCapabilityKind.PageTreeChanges;
            case PdfMutationStructure.PageAttributes:
                return PdfMutationCapabilityKind.PageAttributeChanges;
            case PdfMutationStructure.PageContent:
            case PdfMutationStructure.PageResources:
            case PdfMutationStructure.TaggedContent:
                return PdfMutationCapabilityKind.ContentChanges;
            case PdfMutationStructure.Catalog:
            case PdfMutationStructure.Navigation:
                return PdfMutationCapabilityKind.CatalogChanges;
            case PdfMutationStructure.AcroForm:
            case PdfMutationStructure.AppearanceStreams when operation != PdfMutationOperation.ModifyAnnotations:
                return PdfMutationCapabilityKind.FormChanges;
            case PdfMutationStructure.AppearanceStreams:
            case PdfMutationStructure.Annotations:
                return PdfMutationCapabilityKind.AnnotationChanges;
            case PdfMutationStructure.InfoDictionary:
            case PdfMutationStructure.XmpMetadata:
                return PdfMutationCapabilityKind.MetadataChanges;
            case PdfMutationStructure.Attachments:
                return PdfMutationCapabilityKind.AttachmentChanges;
            case PdfMutationStructure.Encryption:
                return PdfMutationCapabilityKind.EncryptionChanges;
            case PdfMutationStructure.Signatures:
                return PdfMutationCapabilityKind.SignatureChanges;
            case PdfMutationStructure.ActiveContent:
                return PdfMutationCapabilityKind.ActiveContentChanges;
            case PdfMutationStructure.ObjectGraph when operation == PdfMutationOperation.PrepareExternalSignature || operation == PdfMutationOperation.FinalizeExternalSignature || operation == PdfMutationOperation.EnrichLongTermValidation:
                return PdfMutationCapabilityKind.SignatureChanges;
            case PdfMutationStructure.ObjectGraph when operation == PdfMutationOperation.ModifyAttachments:
                return PdfMutationCapabilityKind.AttachmentChanges;
            case PdfMutationStructure.ObjectGraph when operation == PdfMutationOperation.ChangeEncryption:
                return PdfMutationCapabilityKind.EncryptionChanges;
            case PdfMutationStructure.ObjectGraph when operation == PdfMutationOperation.ModifyJavaScript:
                return PdfMutationCapabilityKind.ActiveContentChanges;
            case PdfMutationStructure.ObjectGraph:
                return PdfMutationCapabilityKind.ContentChanges;
            default:
                throw new ArgumentOutOfRangeException(nameof(structure), structure, "Unsupported PDF mutation structure.");
        }
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<T> ReadOnly<T>(params T[] values) => Array.AsReadOnly(values);

    private static void Add<T>(List<T> values, T value) where T : notnull {
        if (!values.Contains(value)) {
            values.Add(value);
        }
    }

    private static void ValidateOperation(PdfMutationOperation operation) {
        int value = (int)operation;
        if (value < (int)PdfMutationOperation.UpdateMetadata || value > (int)PdfMutationOperation.RotatePages) {
            throw new ArgumentOutOfRangeException(nameof(operation), operation, "Unsupported PDF mutation operation.");
        }
    }

    private static void ValidateExecutionPreference(PdfMutationExecutionPreference executionPreference) {
        int value = (int)executionPreference;
        if (value < (int)PdfMutationExecutionPreference.Auto || value > (int)PdfMutationExecutionPreference.RequireAppendOnly) {
            throw new ArgumentOutOfRangeException(nameof(executionPreference), executionPreference, "Unsupported PDF mutation execution preference.");
        }
    }
}
