using OfficeIMO.Internal;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner : IPdfRedactionWorkflowRunner {
    /// <inheritdoc />
    public async Task<PdfRedactionWorkflowResult> RunRedactionAsync(
        PdfRedactionWorkflowRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        PdfRedactionWorkflowRequest executionRequest = SnapshotRedactionRequest(request);
        PreparedRedactionResult prepared;
        try {
            prepared = await PrepareRedactionAsync(executionRequest, progress, cancellationToken).ConfigureAwait(false);
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            return FailedRedactionResult(executionRequest, OfficeWorkflowStatus.Canceled, "Redaction workflow cancelled.", "Cancelled", OfficeDiagnosticSeverity.Information);
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            return FailedRedactionResult(executionRequest, OfficeWorkflowStatus.Failed, "Redaction workflow failed.", "RedactionWorkflowFailed", OfficeDiagnosticSeverity.Error, exception);
        }

        try {
            cancellationToken.ThrowIfCancellationRequested();
            PublishPreparedFiles(prepared.Files, executionRequest.FileConflict, cancellationToken);
            Report(progress, executionRequest.Id, "complete", prepared.Result.Summary, 1D);
            return prepared.Result;
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            return FailedRedactionResult(executionRequest, OfficeWorkflowStatus.Canceled, "Redaction workflow cancelled before publication.", "Cancelled", OfficeDiagnosticSeverity.Information);
        } catch (RedactionBackupCleanupException exception) {
            return MarkPublishedWithCleanupFailure(prepared.Result, exception);
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            return FailedRedactionResult(executionRequest, OfficeWorkflowStatus.Failed, "Redaction publication failed.", "RedactionPublicationFailed", OfficeDiagnosticSeverity.Error, exception);
        }
    }

    /// <inheritdoc />
    public async Task<PdfRedactionBatchResult> RunRedactionBatchAsync(
        IEnumerable<PdfRedactionWorkflowRequest> requests,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default) =>
        await RunAtomicRedactionBatchAsync(requests, manifestPath: null, maximumManifestBytes: 0L, manifestConflictPolicy: null, progress, cancellationToken).ConfigureAwait(false);

    private async Task<PdfRedactionBatchResult> RunAtomicRedactionBatchAsync(
        IEnumerable<PdfRedactionWorkflowRequest> requests,
        string? manifestPath,
        long maximumManifestBytes,
        OfficeFileConflictPolicy? manifestConflictPolicy,
        IProgress<OfficeWorkflowProgress>? progress,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(requests);
        const int absoluteMaximumBatchItems = 10_000;
        var snapshots = new List<PdfRedactionWorkflowRequest>();
        int configuredMaximum = absoluteMaximumBatchItems;
        foreach (PdfRedactionWorkflowRequest supplied in requests) {
            cancellationToken.ThrowIfCancellationRequested();
            if (supplied is null) throw new ArgumentException("Batch requests cannot contain null entries.", nameof(requests));
            PdfRedactionWorkflowRequest snapshot = SnapshotRedactionRequest(supplied);
            configuredMaximum = Math.Min(configuredMaximum, snapshot.Limits.MaxBatchItems);
            if (snapshots.Count >= configuredMaximum || snapshots.Count >= absoluteMaximumBatchItems) {
                throw new RedactionWorkflowException($"The redaction batch exceeds the configured {configuredMaximum}-item limit.");
            }
            snapshots.Add(snapshot);
        }
        PdfRedactionWorkflowRequest[] batch = snapshots.ToArray();
        if (batch.Any(static request => request.Limits is null || request.Limits.MaxBatchItems <= 0 || request.Limits.MaxConcurrency <= 0 || request.Limits.MaxConcurrency > 32 || request.Limits.MaxBatchPreparedBytes <= 0)) throw new ArgumentException("Every batch request requires valid positive batch limits and MaxConcurrency from 1 through 32.", nameof(requests));
        if (batch.Length == 0) {
            var emptyResult = new PdfRedactionBatchResult(OfficeWorkflowStatus.Completed, Array.Empty<PdfRedactionWorkflowResult>(), true, "The redaction batch was empty.");
            if (manifestPath is null) return emptyResult;
            if (manifestConflictPolicy is not OfficeFileConflictPolicy.Fail and not OfficeFileConflictPolicy.Replace) throw new ArgumentException("An empty atomic redaction batch requires a Fail or Replace manifest conflict policy.", nameof(manifestConflictPolicy));
            byte[] emptyManifest = JsonSerializer.SerializeToUtf8Bytes(new PdfRedactionBatchRecord(emptyResult), PdfRedactionWorkflowJsonContext.Default.PdfRedactionBatchRecord);
            if (emptyManifest.LongLength > maximumManifestBytes) throw new RedactionWorkflowException("Privacy-safe redaction batch manifest exceeds the configured evidence-byte limit.");
            try {
                PublishPreparedFiles(new[] { new PreparedFile(Path.GetFullPath(manifestPath), emptyManifest, manifestPath) }, manifestConflictPolicy.Value, cancellationToken);
                return emptyResult;
            } catch (RedactionBackupCleanupException) {
                return new PdfRedactionBatchResult(OfficeWorkflowStatus.Failed, Array.Empty<PdfRedactionWorkflowResult>(), true, "The empty batch manifest was published, but prior-destination rollback data could not be removed. Host cleanup is required.");
            } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
                return new PdfRedactionBatchResult(OfficeWorkflowStatus.Canceled, Array.Empty<PdfRedactionWorkflowResult>(), false, "The empty batch was cancelled and no manifest was published.");
            } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
                return new PdfRedactionBatchResult(OfficeWorkflowStatus.Failed, Array.Empty<PdfRedactionWorkflowResult>(), false, "The empty batch manifest could not be published: " + exception.GetType().Name + ".");
            }
        }
        OfficeFileConflictPolicy batchConflictPolicy = batch[0].FileConflict;
        if (batchConflictPolicy == OfficeFileConflictPolicy.Rename || batch.Any(request => request.FileConflict != batchConflictPolicy)) throw new ArgumentException("An atomic redaction batch requires one shared Fail or Replace conflict policy.", nameof(requests));

        int maximumConcurrency = batch.Min(static request => request.Limits.MaxConcurrency);
        long maximumPreparedBytes = batch.Min(static request => request.Limits.MaxBatchPreparedBytes);
        var preparedBudget = new PreparedByteBudget(maximumPreparedBytes);
        var prepared = new PreparedRedactionResult?[batch.Length];
        var reservations = new PreparedByteReservation?[batch.Length];
        var errors = new Exception?[batch.Length];
        using (var gate = new SemaphoreSlim(maximumConcurrency, maximumConcurrency)) {
            Task[] preparations = batch.Select((request, index) => Task.Run(async () => {
                try {
                    await gate.WaitAsync(cancellationToken).ConfigureAwait(false);
                    try {
                        long maximumItemBytes = GetMaximumPreparedBytes(request);
                        using PreparedByteReservation pendingReservation = preparedBudget.Reserve(maximumItemBytes);
                        int batchIndex = index;
                        var itemProgress = progress is null ? null : new InlineProgress<OfficeWorkflowProgress>(item => progress.Report(
                            new OfficeWorkflowProgress(item.RequestId, item.Stage, $"{batchIndex + 1} of {batch.Length} · {item.Message}", item.Fraction, (batchIndex + item.Fraction) / batch.Length)));
                        PreparedRedactionResult item = await PrepareRedactionAsync(request, itemProgress, cancellationToken).ConfigureAwait(false);
                        pendingReservation.Resize(item.Files.Sum(static file => (long)file.Bytes.Length));
                        reservations[index] = pendingReservation.Transfer();
                        prepared[index] = item;
                    } finally {
                        gate.Release();
                    }
                } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
                    errors[index] = exception;
                }
            }, CancellationToken.None)).ToArray();
            await Task.WhenAll(preparations).ConfigureAwait(false);
        }
        if (errors.Any(static error => error is not null)) {
            PdfRedactionWorkflowResult[] results = batch.Select((request, index) => prepared[index]?.Result ??
                (errors[index] is OperationCanceledException && cancellationToken.IsCancellationRequested
                    ? FailedRedactionResult(request, OfficeWorkflowStatus.Canceled, "Redaction batch cancelled before publication.", "Cancelled", OfficeDiagnosticSeverity.Information)
                    : FailedRedactionResult(request, OfficeWorkflowStatus.Failed, "Redaction batch preparation failed.", "RedactionWorkflowFailed", OfficeDiagnosticSeverity.Error, errors[index]))).ToArray();
            OfficeWorkflowStatus status = cancellationToken.IsCancellationRequested ? OfficeWorkflowStatus.Canceled : OfficeWorkflowStatus.Failed;
            for (int index = 0; index < results.Length; index++) {
                if (prepared[index] is not null) results[index] = MarkNotPublished(prepared[index]!.Result, status, "No artifact was published because the atomic batch did not complete.");
            }
            DisposeReservations(reservations);
            return new PdfRedactionBatchResult(status, results, false, "No batch artifacts were published because one or more items did not prepare successfully.");
        }
        PreparedRedactionResult[] completedPreparations = prepared.Select(static item => item!).ToArray();
        PreparedByteReservation? manifestReservation = null;

        try {
            List<PreparedFile> files = completedPreparations.SelectMany(static item => item.Files).ToList();
            if (manifestPath is not null) {
                var projectedResult = new PdfRedactionBatchResult(OfficeWorkflowStatus.Completed, completedPreparations.Select(static item => item.Result).ToArray(), true, $"Published {batch.Length} redaction workflow item(s) atomically.");
                byte[] manifestBytes = JsonSerializer.SerializeToUtf8Bytes(new PdfRedactionBatchRecord(projectedResult), PdfRedactionWorkflowJsonContext.Default.PdfRedactionBatchRecord);
                if (manifestBytes.LongLength > maximumManifestBytes) throw new RedactionWorkflowException("Privacy-safe redaction batch manifest exceeds the configured evidence-byte limit.");
                manifestReservation = preparedBudget.Reserve(manifestBytes.LongLength);
                files.Add(new PreparedFile(Path.GetFullPath(manifestPath), manifestBytes, manifestPath));
            }
            EnsureUniqueDestinations(files);
            EnsureDestinationsDoNotReplaceReviewedInputs(files, batch);
            PublishPreparedFiles(files, batchConflictPolicy, cancellationToken);
            manifestReservation?.Dispose();
            DisposeReservations(reservations);
            return new PdfRedactionBatchResult(OfficeWorkflowStatus.Completed, completedPreparations.Select(static item => item.Result).ToArray(), true, $"Published {batch.Length} redaction workflow item(s) atomically.");
        } catch (RedactionBackupCleanupException exception) {
            manifestReservation?.Dispose();
            DisposeReservations(reservations);
            PdfRedactionWorkflowResult[] affected = completedPreparations.Select(item => MarkPublishedWithCleanupFailure(item.Result, exception)).ToArray();
            return new PdfRedactionBatchResult(OfficeWorkflowStatus.Failed, affected, true, "The atomic batch was published, but prior-destination rollback data could not be removed. Host cleanup is required.");
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            manifestReservation?.Dispose();
            DisposeReservations(reservations);
            return new PdfRedactionBatchResult(OfficeWorkflowStatus.Canceled, completedPreparations.Select(static item => MarkNotPublished(item.Result, OfficeWorkflowStatus.Canceled, "The atomic batch was cancelled; no artifact was published.")).ToArray(), false, "The batch was cancelled and publication was rolled back.");
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            manifestReservation?.Dispose();
            DisposeReservations(reservations);
            PdfRedactionWorkflowResult[] failed = completedPreparations.Select(item => MarkNotPublished(item.Result, OfficeWorkflowStatus.Failed, "Atomic batch publication failed; no artifact was committed.", exception)).ToArray();
            return new PdfRedactionBatchResult(OfficeWorkflowStatus.Failed, failed, false, "Atomic batch publication failed and published files were rolled back.");
        }
    }

    private static async Task<PreparedRedactionResult> PrepareRedactionAsync(
        PdfRedactionWorkflowRequest request,
        IProgress<OfficeWorkflowProgress>? progress,
        CancellationToken cancellationToken) {
        ValidateRedactionRequest(request);
        Report(progress, request.Id, "validate", "Validating source, recipe, and resource limits", 0.05D);
        byte[] originalSource = await ReadFileBoundedAsync(request.InputPath, request.Limits.MaxInputBytes,
            cancellationToken, request.PhysicalInputRoot).ConfigureAwait(false);
        string originalSourceSha = ComputeSha256(originalSource);
        string recipeSha = ComputeRecipeSha256(request.Recipe);
        PdfLoadOptions loadOptions = CreateRedactionLoadOptions(request, request.OwnerPassword);
        PdfDocumentPreflight originalPreflight = PdfInspector.Preflight(originalSource, loadOptions);
        int sourceSignatureCount = Math.Max(
            originalPreflight.Probe.Security.SignatureCount,
            originalPreflight.Probe.HasSignatures ? 1 : 0);
        if (originalPreflight.Probe.HasSignatures && request.Recipe.SignaturePolicy == PdfRedactionSignaturePolicy.RejectSignedSource) {
            throw new RedactionWorkflowException("The recipe rejects signed sources because permanent redaction invalidates their signatures. Select an explicit derivative policy.");
        }
        if (request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify &&
            request.Recipe.SignaturePolicy == PdfRedactionSignaturePolicy.CreateAndSignDerivative &&
            request.OutputSigner is null) {
            throw new RedactionWorkflowException("CreateAndSignDerivative requires a runtime output signer.");
        }

        byte[] planningSource = originalSource;
        PdfLoadOptions planningOptions = loadOptions;
        if (originalPreflight.Probe.HasEncryption) {
            if (request.Recipe.EncryptedDocumentPolicy == PdfRedactionEncryptedDocumentPolicy.Reject) {
                throw new RedactionWorkflowException("The recipe rejects encrypted PDFs. Select an explicit authenticated encryption policy and supply the owner password at runtime.");
            }
            if ((request.OwnerPassword == null || string.IsNullOrWhiteSpace(request.OwnerPassword))) throw new RedactionWorkflowException("An owner password is required by the encrypted-document policy.");
            if (!originalPreflight.Probe.Security.HasOwnerAuthorization) throw new RedactionWorkflowException("The supplied credential did not authenticate as the PDF owner password.");
            if (originalPreflight.Probe.HasSignatures) {
                planningSource = PdfDocument.Load(originalSource, loadOptions).Security.CreateUnsignedDerivative(cancellationToken).Pdf;
                planningOptions = CreateRedactionLoadOptions(request);
            } else if (request.Recipe.EncryptedDocumentPolicy is PdfRedactionEncryptedDocumentPolicy.Decrypt or PdfRedactionEncryptedDocumentPolicy.DecryptAndReencrypt) {
                planningSource = PdfDocument.Load(originalSource, loadOptions).Security.Decrypt(request.OwnerPassword).Pdf;
                planningOptions = CreateRedactionLoadOptions(request);
            }
        } else if (request.Recipe.EncryptedDocumentPolicy != PdfRedactionEncryptedDocumentPolicy.Reject) {
            throw new RedactionWorkflowException("Decrypt and DecryptAndReencrypt policies require an encrypted source PDF.");
        }
        if (originalPreflight.Probe.HasSignatures && !originalPreflight.Probe.HasEncryption) {
            planningSource = PdfDocument.Load(originalSource, loadOptions).Security.CreateUnsignedDerivative(cancellationToken).Pdf;
            planningOptions = CreateRedactionLoadOptions(request);
        }
        if (request.Mode != PdfRedactionWorkflowMode.PlanOnly && request.Recipe.EncryptedDocumentPolicy == PdfRedactionEncryptedDocumentPolicy.DecryptAndReencrypt && request.OutputEncryption is null) {
            throw new RedactionWorkflowException("DecryptAndReencrypt apply and verification require runtime OutputEncryption settings.");
        }

        cancellationToken.ThrowIfCancellationRequested();
        Report(progress, request.Id, "plan", "Building source-bound native and region candidates", 0.2D);
        PdfDocument document = PdfDocument.Load(planningSource, planningOptions);
        CandidatePlan candidatePlan = await BuildCandidatePlanAsync(document, request, originalSourceSha, cancellationToken).ConfigureAwait(false);
        if (candidatePlan.Candidates.Count > request.Limits.MaxCandidates) throw new RedactionWorkflowException($"The plan produced {candidatePlan.Candidates.Count} candidates, above the configured {request.Limits.MaxCandidates}-candidate limit.");
        if (candidatePlan.AreaCount > request.Limits.MaxAreas) throw new RedactionWorkflowException($"The plan produced {candidatePlan.AreaCount} areas, above the configured {request.Limits.MaxAreas}-area limit.");

        if (request.Mode == PdfRedactionWorkflowMode.PlanOnly) {
            var result = new PdfRedactionWorkflowResult(request.Id, request.Mode, OfficeWorkflowStatus.Completed, $"Planned {candidatePlan.Candidates.Count} privacy-safe redaction candidate(s).", originalSourceSha, recipeSha, candidatePlan.Candidates, null, NormalizeOptionalPath(request.EvidencePath), null, candidatePlan.Diagnostics);
            return CreatePreparedResult(result, request, outputBytes: null);
        }

        ValidateDecisions(request.Decisions!, originalSourceSha, recipeSha, candidatePlan.Candidates);
        HashSet<string> approvedIds = new(request.Decisions!.ApprovedCandidateIds, StringComparer.Ordinal);
        PdfRedactionArea[] approvedAreas = candidatePlan.CandidateAreas
            .Where((_, index) => approvedIds.Contains(candidatePlan.Candidates[index].Id))
            .SelectMany(static areas => areas)
            .ToArray();
        Report(progress, request.Id, request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify ? "apply" : "verify", "Using the reviewed source-bound candidate set", 0.48D);

        byte[] output;
        PdfRedactionWorkflowEvidence evidence;
        if (request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify) {
            if (approvedAreas.Length == 0) {
                output = planningSource.ToArray();
                if (request.Recipe.EncryptedDocumentPolicy == PdfRedactionEncryptedDocumentPolicy.DecryptAndReencrypt) {
                    output = PdfDocument.Load(output, CreateRedactionLoadOptions(request)).Security.Encrypt(request.OutputEncryption!).Pdf;
                }
                if (output.LongLength > request.Limits.MaxOutputBytes) throw new RedactionWorkflowException("Redacted output exceeds the configured output-byte limit.");
                PdfLoadOptions finalOutputOptions = GetOutputLoadOptions(request);
                ValidateFinalArtifactEncryptionPolicy(output, request, finalOutputOptions, cancellationToken);
                (output, RedactionSignatureEvidence signature) = ApplyDerivativeSignature(output, request, finalOutputOptions, sourceSignatureCount, cancellationToken);
                if (output.LongLength > request.Limits.MaxOutputBytes) throw new RedactionWorkflowException("Redacted output exceeds the configured output-byte limit after signing.");
                ValidateFinalArtifactEncryptionPolicy(output, request, finalOutputOptions, cancellationToken);
                IReadOnlyList<string> externalValidators = ValidateExternalArtifact(output, request, finalOutputOptions, cancellationToken);
                evidence = CreateEmptyEvidence(originalSourceSha, ComputeSha256(output), recipeSha, request, candidatePlan,
                    originalPreflight.Probe.HasEncryption ? request.Recipe.EncryptedDocumentPolicy.ToString() : "NoRewrite", signature, externalValidators);
            } else {
                PdfRedactionPlan approvedPlan = document.Redactions.Plan(approvedAreas, cancellationToken: cancellationToken);
                var applyOptions = new PdfRedactionApplyOptions {
                    CleanupScope = request.Recipe.CleanupScope,
                    RemoveIntersectingPaths = request.Recipe.RemoveIntersectingPaths,
                    UnsupportedImagePolicy = request.Recipe.UnsupportedImagePolicy
                };
                PdfRedactionApplyResult applied = document.Redactions.Apply(
                    approvedPlan,
                    applyOptions,
                    new PdfRedactionVerificationOptions { RequireCompleteStreamInspection = true, CheckManagedRendering = true }, cancellationToken: cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                output = applied.Pdf;
                if (request.Recipe.EncryptedDocumentPolicy == PdfRedactionEncryptedDocumentPolicy.DecryptAndReencrypt) {
                    output = PdfDocument.Load(output, CreateRedactionLoadOptions(request)).Security.Encrypt(request.OutputEncryption!).Pdf;
                }
                PdfLoadOptions finalOutputOptions = GetOutputLoadOptions(request);
                ValidateFinalArtifactEncryptionPolicy(output, request, finalOutputOptions, cancellationToken);
                PdfRedactionVerificationReport finalVerification = PdfDocument.Load(output, finalOutputOptions).Redactions.VerifyAppliedPlan(
                    approvedPlan,
                    new PdfRedactionVerificationOptions { RequireCompleteStreamInspection = true, CheckManagedRendering = true }, cancellationToken: cancellationToken);
                if (!finalVerification.IsVerified) throw new RedactionWorkflowException("The final protected-document artifact failed redaction verification; no artifact will be published.");
                (output, RedactionSignatureEvidence signature) = ApplyDerivativeSignature(output, request, finalOutputOptions, sourceSignatureCount, cancellationToken);
                ValidateFinalArtifactEncryptionPolicy(output, request, finalOutputOptions, cancellationToken);
                IReadOnlyList<string> externalValidators = ValidateExternalArtifact(output, request, finalOutputOptions, cancellationToken);
                int ocrResidualCount = candidatePlan.OcrUsed
                    ? await CountOcrResidualsAsync(PdfDocument.Load(output, finalOutputOptions), request, approvedAreas, cancellationToken).ConfigureAwait(false)
                    : 0;
                if (output.LongLength > request.Limits.MaxOutputBytes) throw new RedactionWorkflowException("Redacted output exceeds the configured output-byte limit.");
                evidence = CreateEvidence(originalSourceSha, ComputeSha256(output), recipeSha, request, candidatePlan, applied.Evidence, ocrResidualCount, signature, externalValidators);
                if (!evidence.Verified) throw new RedactionWorkflowException("Redaction verification was inconclusive or found residual content; no artifact will be published.");
            }
        } else {
            byte[] existingOutput = await ReadFileBoundedAsync(request.OutputPath!, request.Limits.MaxOutputBytes,
                cancellationToken, request.PhysicalOutputRoot).ConfigureAwait(false);
            PdfLoadOptions outputOptions = GetOutputLoadOptions(request);
            ValidateFinalArtifactEncryptionPolicy(existingOutput, request, outputOptions, cancellationToken);
            RedactionSignatureEvidence signature = InspectDerivativeSignature(existingOutput, outputOptions, request, sourceSignatureCount);
            IReadOnlyList<string> externalValidators = ValidateExternalArtifact(existingOutput, request, outputOptions, cancellationToken);
            (byte[] verificationOutput, PdfLoadOptions verificationOptions) = CreateSignatureFreeVerificationArtifact(existingOutput, outputOptions, request, cancellationToken);
            if (approvedAreas.Length == 0) {
                string existingOutputSha = ComputeSha256(existingOutput);
                if (request.Recipe.EncryptedDocumentPolicy == PdfRedactionEncryptedDocumentPolicy.DecryptAndReencrypt ||
                    request.Recipe.SignaturePolicy == PdfRedactionSignaturePolicy.CreateAndSignDerivative) {
                    if ((request.ExpectedOutputSha256 == null || string.IsNullOrWhiteSpace(request.ExpectedOutputSha256)) || !string.Equals(request.ExpectedOutputSha256, existingOutputSha, StringComparison.OrdinalIgnoreCase)) {
                        throw new RedactionWorkflowException("Zero-area verification of a re-encrypted artifact requires its trusted expected output SHA-256 from prior apply evidence.");
                    }
                } else {
                    byte[] expected = originalPreflight.Probe.HasEncryption ? planningSource : originalSource;
                    if (!expected.AsSpan().SequenceEqual(verificationOutput)) throw new RedactionWorkflowException("With no approved candidates, existing-output verification requires the exact policy-transformed source artifact.");
                }
                evidence = CreateEmptyEvidence(originalSourceSha, existingOutputSha, recipeSha, request, candidatePlan,
                    originalPreflight.Probe.HasEncryption ? request.Recipe.EncryptedDocumentPolicy.ToString() : "NoRewrite", signature, externalValidators);
            } else {
                PdfRedactionPlan approvedPlan = document.Redactions.Plan(approvedAreas, cancellationToken: cancellationToken);
                PdfRedactionVerificationReport verification = PdfDocument.Load(verificationOutput, verificationOptions).Redactions.VerifyAppliedPlan(
                    approvedPlan,
                    new PdfRedactionVerificationOptions { RequireCompleteStreamInspection = true, CheckManagedRendering = true }, cancellationToken: cancellationToken);
                int ocrResidualCount = candidatePlan.OcrUsed
                    ? await CountOcrResidualsAsync(PdfDocument.Load(verificationOutput, verificationOptions), request, approvedAreas, cancellationToken).ConfigureAwait(false)
                    : 0;
                evidence = CreateVerificationEvidence(originalSourceSha, ComputeSha256(existingOutput), recipeSha, request, candidatePlan, approvedPlan, verification, ocrResidualCount, signature, externalValidators);
            }
            output = Array.Empty<byte>();
            if (!evidence.Verified) throw new RedactionWorkflowException("Existing-output verification was inconclusive or found residual content.");
        }

        string? publishedOutput = request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify ? NormalizeOptionalPath(request.OutputPath) : NormalizeOptionalPath(request.OutputPath);
        string? evidencePath = NormalizeOptionalPath(request.EvidencePath);
        evidence.Entities = candidatePlan.Candidates.Where(candidate => candidate.Entities.Count > 0 && approvedIds.Contains(candidate.Id)).ToArray();
        var completed = new PdfRedactionWorkflowResult(request.Id, request.Mode, OfficeWorkflowStatus.Completed,
            request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify ? $"Applied and verified {approvedAreas.Length} approved candidate(s)." : $"Verified {approvedAreas.Length} approved candidate(s) against the existing output.",
            originalSourceSha, recipeSha, candidatePlan.Candidates, publishedOutput, evidencePath, evidence, candidatePlan.Diagnostics);
        return CreatePreparedResult(completed, request, request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify ? output : null);
    }

    private static async Task<CandidatePlan> BuildCandidatePlanAsync(PdfDocument document, PdfRedactionWorkflowRequest request, string sourceSha, CancellationToken cancellationToken) {
        var candidateAreaSets = new List<IReadOnlyList<PdfRedactionArea>>();
        var origins = new List<CandidateOrigin>();
        var diagnostics = new List<OfficeDiagnostic>();
        bool ocrUsed = false;
        void AddCandidate(IReadOnlyList<PdfRedactionArea> areas, CandidateOrigin origin) {
            if (candidateAreaSets.Count >= request.Limits.MaxCandidates) throw new RedactionWorkflowException($"Candidate discovery exceeded the configured {request.Limits.MaxCandidates}-candidate limit.");
            candidateAreaSets.Add(areas);
            origins.Add(origin);
        }
        int RemainingSearchBudget() => Math.Max(1, request.Limits.MaxCandidates - candidateAreaSets.Count);
        foreach (PdfRedactionRule rule in request.Recipe.Rules) {
            cancellationToken.ThrowIfCancellationRequested();
            if (rule.Kind == PdfRedactionRuleKind.RedactAnnotations) {
                foreach (PdfAnnotation annotation in document.Reader.AnnotationsBySubtype("Redact")
                    .Where(static annotation => annotation.PageNumber.HasValue && (annotation.QuadPoints.Count >= 8 || annotation.Width > 0D && annotation.Height > 0D))) {
                    IReadOnlyList<PdfRedactionArea> areas = ApplyPolicies(PdfRedactionRegion.FromRedactAnnotation(annotation).Areas, rule.ContentScope, rule.AppearanceMode);
                    AddCandidate(areas, new CandidateOrigin("annotation", rule.Name, rule.ContentScope, rule.AppearanceMode, null, null, null, null));
                }
                continue;
            }

            PdfRedactionSearchOptions search = BuildSearchOptions(request.Recipe, rule, RemainingSearchBudget());
            int nativeCount = 0;
            if (request.Recipe.DetectionMode != PdfRedactionDetectionMode.OcrOnly) {
                PdfRedactionPlan nativePlan = document.Redactions.Search(search, cancellationToken: cancellationToken);
                if (!nativePlan.IsReviewable) throw new RedactionWorkflowException($"Native search for rule '{rule.Name}' is blocked: " +
                    string.Join(", ", nativePlan.Findings.Where(static finding => finding.Severity == OfficeDiagnosticSeverity.Error).Select(static finding => finding.Code)));
                foreach (PdfRedactionArea area in nativePlan.Areas) {
                    AddCandidate(new[] { area.WithPolicies(rule.ContentScope, rule.AppearanceMode) }, new CandidateOrigin("native", rule.Name, rule.ContentScope, rule.AppearanceMode, area.Entities.Count == 0 ? null : area.Entities.Min(static item => item.Confidence), null, null, null));
                }
                nativeCount = nativePlan.Areas.Count;
            }

            bool runOcr = rule.Kind is PdfRedactionRuleKind.Literal or PdfRedactionRuleKind.Regex &&
                (request.Recipe.DetectionMode == PdfRedactionDetectionMode.OcrOnly ||
                 request.Recipe.DetectionMode == PdfRedactionDetectionMode.NativeAndOcr ||
                 request.Recipe.DetectionMode == PdfRedactionDetectionMode.NativeThenOcr && nativeCount == 0);
            if (!runOcr) continue;
            if (request.OcrEngine is null) throw new RedactionWorkflowException("The recipe requires OCR but no runtime OCR engine was supplied.");
            search = BuildSearchOptions(request.Recipe, rule, RemainingSearchBudget());
            PdfOcrRedactionSearchResult ocr = await document.SearchRedactionCandidatesWithOcrAsync(request.OcrEngine, search, request.OcrOptions, cancellationToken).ConfigureAwait(false);
            string safeProvider = FingerprintEvidenceIdentifier(request.OcrEngine.Id) ?? "ocr-provider";
            foreach (PdfOcrRedactionCandidate candidate in ocr.Candidates) {
                AddCandidate(
                    new[] { candidate.Area.WithPolicies(rule.ContentScope, rule.AppearanceMode) },
                    new CandidateOrigin("ocr", rule.Name, rule.ContentScope, rule.AppearanceMode, candidate.MinimumConfidence, safeProvider, FingerprintEvidenceIdentifier(candidate.Model), FingerprintEvidenceIdentifier(candidate.Language)));
            }
            ocrUsed = true;
            diagnostics.Add(WorkflowDiagnostics.Create("OcrCandidateDiscovery", $"OCR contributed {ocr.Candidates.Count} privacy-safe candidate(s) for rule '{rule.Name}'.", details: new Dictionary<string, string> { ["provider"] = safeProvider, ["rule"] = rule.Name, ["candidateCount"] = ocr.Candidates.Count.ToString(System.Globalization.CultureInfo.InvariantCulture) }));
        }

        foreach (PdfRedactionRecipeRegion region in request.Recipe.Regions) {
            PdfRedactionRegion normalized = ConvertRegion(region);
            AddCandidate(ApplyPolicies(normalized.Areas, region.ContentScope, region.AppearanceMode), new CandidateOrigin("region:" + normalized.Kind, region.Name, region.ContentScope, region.AppearanceMode, null, null, null, null));
        }

        var candidateAreas = new List<IReadOnlyList<PdfRedactionArea>>();
        var candidates = new List<PdfRedactionWorkflowCandidate>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (int index = 0; index < candidateAreaSets.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<PdfRedactionArea> areas = candidateAreaSets[index];
            CandidateOrigin origin = origins[index];
            string originIdentity = string.Join("|", origin.Origin, origin.RuleName, origin.ContentScope, origin.AppearanceMode, origin.Provider ?? string.Empty, origin.Model ?? string.Empty, origin.Language ?? string.Empty, origin.Confidence?.ToString("R", System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty);
            string id = ComputeCandidateId(sourceSha, originIdentity, areas);
            if (!seen.Add(id)) continue;
            candidateAreas.Add(areas);
            candidates.Add(new PdfRedactionWorkflowCandidate(id, origin.Origin, origin.RuleName, origin.ContentScope, origin.AppearanceMode, areas, origin.Confidence, origin.Provider, origin.Model, origin.Language));
        }
        return new CandidatePlan(candidateAreas, candidates, diagnostics, ocrUsed);
    }

    private static PdfRedactionSearchOptions BuildSearchOptions(PdfRedactionRecipe recipe, PdfRedactionRule rule, int maximumCandidates) {
        PdfRedactionSearchOptions search = new PdfRedactionSearchOptions { MatchCase = recipe.MatchCase, TextSelection = rule.TextSelection, ContentScope = rule.ContentScope, RegexTimeout = TimeSpan.FromMilliseconds(recipe.RegexTimeoutMilliseconds), MaxCandidates = maximumCandidates };
        switch (rule.Kind) {
            case PdfRedactionRuleKind.Literal:
                search.AddLiteral(rule.Value!);
                break;
            case PdfRedactionRuleKind.Entity:
                search.AddEntity(rule.Value!.Split(',').Select(static value => value.Trim()).ToArray());
                if (rule.MinimumConfidence is double minimum) search.MinimumConfidence = minimum;
                break;
            case PdfRedactionRuleKind.Regex:
                search.AddRegex(rule.Value!);
                break;
            case PdfRedactionRuleKind.FormField:
                search.AddFormField(rule.Value!);
                break;
            case PdfRedactionRuleKind.LogicalKind:
                if (!Enum.TryParse(rule.Value!, ignoreCase: true, out PdfLogicalElementKind kind) || !OfficeRuntimeCompatibility.IsDefined(kind)) throw new ArgumentException("Unknown logical element kind in redaction recipe.");
                search.AddLogicalKind(kind);
                break;
            default:
                throw new ArgumentException("The supplied rule cannot be represented as a text search.");
        }
        return search;
    }

    private static string? FingerprintEvidenceIdentifier(string? value) {
        if ((value == null || string.IsNullOrWhiteSpace(value))) return null;
        return "sha256-" + ComputeSha256(System.Text.Encoding.UTF8.GetBytes(value.Trim())).ToLowerInvariant();
    }

    private static IReadOnlyList<PdfRedactionArea> ApplyPolicies(IReadOnlyList<PdfRedactionArea> areas, PdfRedactionContentScope contentScope, PdfRedactionAppearanceMode appearanceMode) =>
        areas.Select(area => area.WithPolicies(contentScope, appearanceMode)).ToArray();

    private static PdfRedactionRegion ConvertRegion(PdfRedactionRecipeRegion region) {
        if (region is null) throw new ArgumentException("Recipe regions cannot contain null entries.");
        PdfRedactionPoint[] points = region.Points.Select(static point => new PdfRedactionPoint(point.X, point.Y)).ToArray();
        return region.Kind switch {
            PdfRedactionRegionKind.Rectangle => PdfRedactionRegion.Rectangle(region.PageNumber, region.X, region.Y, region.Width, region.Height, region.Label),
            PdfRedactionRegionKind.Quadrilateral => PdfRedactionRegion.Quadrilateral(region.PageNumber, points, region.Label),
            PdfRedactionRegionKind.Polygon => PdfRedactionRegion.Polygon(region.PageNumber, points, region.Label),
            PdfRedactionRegionKind.Freehand => PdfRedactionRegion.Freehand(region.PageNumber, points, region.StrokeWidth, region.Label),
            PdfRedactionRegionKind.Group => PdfRedactionRegion.Group(region.PageNumber, region.Areas.Select(ConvertRegion).SelectMany(static item => item.Areas), region.Label),
            _ => throw new ArgumentException("Unknown redaction region kind.")
        };
    }

    private static void ValidateRedactionRequest(PdfRedactionWorkflowRequest request) {
        if (request.Recipe == null) throw new ArgumentNullException("request.Recipe");
        if (request.Limits == null) throw new ArgumentNullException("request.Limits");
        if (request.ExternalValidators == null) throw new ArgumentNullException("request.ExternalValidators");
        if (!OfficeRuntimeCompatibility.IsDefined(request.Mode)) throw new ArgumentException("Redaction workflow mode is not defined.");
        if (!OfficeRuntimeCompatibility.IsDefined(request.FileConflict)) throw new ArgumentException("Redaction conflict policy is not defined.");
        if (!OfficeRuntimeCompatibility.IsDefined(request.Recipe.DetectionMode) ||
            (request.Recipe.CleanupScope & ~PdfRedactionCleanupScope.All) != 0 ||
            !OfficeRuntimeCompatibility.IsDefined(request.Recipe.UnsupportedImagePolicy) || !OfficeRuntimeCompatibility.IsDefined(request.Recipe.EncryptedDocumentPolicy) ||
            !OfficeRuntimeCompatibility.IsDefined(request.Recipe.SignaturePolicy)) {
            throw new ArgumentException("The redaction recipe contains an undefined policy value.");
        }
        if (request.OutputEncryption is not null && !OfficeRuntimeCompatibility.IsDefined(request.OutputEncryption.Algorithm)) throw new ArgumentException("Output encryption algorithm is not defined.");
        if ((request.Id == null || string.IsNullOrWhiteSpace(request.Id))) throw new ArgumentException("Request id cannot be empty.");
        if ((request.InputPath == null || string.IsNullOrWhiteSpace(request.InputPath)) || !File.Exists(request.InputPath)) throw new FileNotFoundException("Redaction input PDF was not found.", request.InputPath);
        if (!string.Equals(Path.GetExtension(request.InputPath), ".pdf", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("Redaction input must be a PDF.");
        if (request.ExternalValidators.Count > 16 || request.ExternalValidators.Any(static validator => validator is null)) throw new ArgumentException("External validator collections accept at most 16 non-null validators.");
        if (request.Recipe.SignaturePolicy != PdfRedactionSignaturePolicy.CreateAndSignDerivative && (request.OutputSigner is not null || request.OutputSignatureOptions is not null)) throw new ArgumentException("Output signer settings require CreateAndSignDerivative.");
        if (request.Recipe.Rules is null || request.Recipe.Regions is null) throw new ArgumentException("Recipe rule and region collections cannot be null.");
        if (!string.Equals(request.Recipe.Schema, PdfRedactionRecipe.CurrentSchema, StringComparison.Ordinal)) throw new ArgumentException("Unsupported redaction recipe schema.");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(request.Recipe.RegexTimeoutMilliseconds, nameof(request.Recipe.RegexTimeoutMilliseconds));
        if (request.Recipe.Rules.Count > request.Limits.MaxRules) throw new RedactionWorkflowException("Recipe rule count exceeds the configured limit.");
        if (request.Limits.MaxInputBytes <= 0 || request.Limits.MaxOutputBytes <= 0 || request.Limits.MaxEvidenceBytes <= 0 || request.Limits.MaxBatchPreparedBytes <= 0 || request.Limits.MaxRules <= 0 || request.Limits.MaxRuleCharacters <= 0 || request.Limits.MaxAreas <= 0 || request.Limits.MaxGeometryPoints <= 0 || request.Limits.MaxCandidates <= 0 || request.Limits.MaxBatchItems <= 0 || request.Limits.MaxConcurrency <= 0 || request.Limits.MaxConcurrency > 32) throw new ArgumentOutOfRangeException(nameof(request.Limits));
        long ruleCharacters = 0;
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (PdfRedactionRule rule in request.Recipe.Rules) {
            if (rule is null || !OfficeRuntimeCompatibility.IsDefined(rule.Kind)) throw new ArgumentException("Recipe rules require known kinds.");
            ValidateRecipeName(rule.Name, "rule", names);
            if (!OfficeRuntimeCompatibility.IsDefined(rule.ContentScope) || !OfficeRuntimeCompatibility.IsDefined(rule.AppearanceMode)) throw new ArgumentException("Recipe rules require known content and appearance policies.");
            if (!OfficeRuntimeCompatibility.IsDefined(rule.TextSelection)) throw new ArgumentException("Recipe rules require a known text selection policy.");
            if (rule.TextSelection == PdfRedactionTextSelection.MatchedGlyphs &&
                (request.Recipe.DetectionMode != PdfRedactionDetectionMode.NativeOnly || rule.Kind is not (PdfRedactionRuleKind.Literal or PdfRedactionRuleKind.Regex or PdfRedactionRuleKind.Entity)))
                throw new ArgumentException("MatchedGlyphs requires a Literal, Regex or Entity rule and NativeOnly detection.");
            if (rule.Kind == PdfRedactionRuleKind.Entity && request.Recipe.DetectionMode != PdfRedactionDetectionMode.NativeOnly)
                throw new ArgumentException("Entity rules require native text detection.");
            if (rule.MinimumConfidence.HasValue && rule.Kind != PdfRedactionRuleKind.Entity)
                throw new ArgumentException("MinimumConfidence requires an entity rule.");
            if (rule.Kind != PdfRedactionRuleKind.RedactAnnotations && (rule.Value == null || string.IsNullOrWhiteSpace(rule.Value))) throw new ArgumentException("Literal, Regex, Entity, FormField, and LogicalKind rules require non-empty values.");
            if (rule.Kind == PdfRedactionRuleKind.RedactAnnotations && !string.IsNullOrEmpty(rule.Value)) throw new ArgumentException("RedactAnnotations does not accept a value.");
            ruleCharacters += rule.Name.Length + rule.Kind.ToString().Length + (rule.Value?.Length ?? 0);
            if (ruleCharacters > request.Limits.MaxRuleCharacters) throw new RedactionWorkflowException("Recipe rule text exceeds the configured character limit.");
        }
        ValidateRegionComplexity(request.Recipe.Regions, request.Limits, names);
        if (request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify && (request.OutputPath == null || string.IsNullOrWhiteSpace(request.OutputPath))) throw new ArgumentException("ApplyAndVerify requires an output path.");
        if (request.Mode == PdfRedactionWorkflowMode.VerifyExistingOutput && ((request.OutputPath == null || string.IsNullOrWhiteSpace(request.OutputPath)) || !File.Exists(request.OutputPath))) throw new FileNotFoundException("VerifyExistingOutput requires an existing output PDF.", request.OutputPath);
        ValidateArtifactPaths(request);
        if (request.Mode != PdfRedactionWorkflowMode.PlanOnly && request.Decisions is null) throw new ArgumentException("Apply and verify require a reviewed decision manifest.");
        if (request.ExpectedOutputSha256 is not null && !IsSha256(request.ExpectedOutputSha256)) throw new ArgumentException("ExpectedOutputSha256 must contain 64 hexadecimal characters.");
        if (request.Mode == PdfRedactionWorkflowMode.PlanOnly && request.Recipe.Rules.Count == 0 && request.Recipe.Regions.Count == 0) throw new ArgumentException("The recipe must contain at least one rule or region.");
        bool needsOcrTextRule = request.Recipe.DetectionMode != PdfRedactionDetectionMode.NativeOnly;
        if (needsOcrTextRule && !request.Recipe.Rules.Any(static rule => rule.Kind is PdfRedactionRuleKind.Literal or PdfRedactionRuleKind.Regex)) throw new ArgumentException("OCR detection requires at least one Literal or Regex rule.");
    }

    private static void ValidateArtifactPaths(PdfRedactionWorkflowRequest request) {
        string input = Path.GetFullPath(request.InputPath);
        string? output = NormalizeOptionalPath(request.OutputPath);
        string? evidence = NormalizeOptionalPath(request.EvidencePath);
        if (request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify && output is not null && OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(input, output)) {
            throw new ArgumentException("Redaction output must be a new artifact path and cannot replace the reviewed input in place.");
        }
        if (evidence is not null && OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(input, evidence)) {
            throw new ArgumentException("Redaction evidence cannot replace the input PDF.");
        }
        if (evidence is not null && output is not null && OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(output, evidence)) {
            throw new ArgumentException("Redaction output and evidence paths must be different.");
        }
        foreach (string protectedInput in request.ProtectedInputPaths) {
            if ((protectedInput == null || string.IsNullOrWhiteSpace(protectedInput))) throw new ArgumentException("Protected input paths cannot be empty.");
            string protectedPath = Path.GetFullPath(protectedInput);
            if ((output is not null && OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(output, protectedPath)) ||
                (evidence is not null && OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(evidence, protectedPath))) {
                throw new ArgumentException("Redaction output and evidence cannot replace a protected recipe, decision, or host input path.");
            }
        }
    }

    private static void ValidateRegionComplexity(IEnumerable<PdfRedactionRecipeRegion> regions, PdfRedactionWorkflowLimits limits, HashSet<string> names) {
        var stack = new Stack<(PdfRedactionRecipeRegion Region, int Depth)>();
        foreach (PdfRedactionRecipeRegion region in regions) stack.Push((region, 1));
        var visited = new HashSet<PdfRedactionRecipeRegion>(OfficeReferenceEqualityComparer<PdfRedactionRecipeRegion>.Instance);
        long geometryEntries = 0;
        long normalizedAreas = 0;
        while (stack.Count > 0) {
            (PdfRedactionRecipeRegion region, int depth) = stack.Pop();
            if (region is null) throw new ArgumentException("Recipe regions cannot contain null entries.");
            if (region.Points is null || region.Areas is null) throw new ArgumentException("Recipe region point and area collections cannot be null.");
            if (!visited.Add(region)) throw new ArgumentException("Recipe region groups cannot contain cycles or reuse the same mutable region instance.");
            if (depth > 16) throw new RedactionWorkflowException("Recipe region nesting exceeds the supported depth of 16.");
            ValidateRecipeName(region.Name, "region", names);
            geometryEntries += region.Points.Count;
            geometryEntries += region.Areas.Count;
            if (!OfficeRuntimeCompatibility.IsDefined(region.Kind) || !OfficeRuntimeCompatibility.IsDefined(region.ContentScope) || !OfficeRuntimeCompatibility.IsDefined(region.AppearanceMode)) throw new ArgumentException("Recipe regions require known geometry, content, and appearance policies.");
            normalizedAreas += region.Kind == PdfRedactionRegionKind.Freehand ? Math.Max(0, region.Points.Count - 1) : region.Kind == PdfRedactionRegionKind.Group ? 0 : 1;
            if (geometryEntries > limits.MaxGeometryPoints) throw new RedactionWorkflowException("Recipe geometry exceeds the configured point limit.");
            if (normalizedAreas > limits.MaxAreas) throw new RedactionWorkflowException("Recipe geometry exceeds the configured normalized-area limit.");
            if (region.Label?.Length > 1_024) throw new RedactionWorkflowException("Recipe region labels cannot exceed 1,024 characters.");
            foreach (PdfRedactionRecipeRegion child in region.Areas) stack.Push((child, depth + 1));
        }
    }

    private static void ValidateRecipeName(string? name, string kind, HashSet<string> names) {
        if ((name == null || string.IsNullOrWhiteSpace(name)) || name.Length > 128 || !IsRecipeNameStart(name[0]) || name.Any(static character => !IsRecipeNameCharacter(character))) {
            throw new ArgumentException($"Redaction {kind} names must be 1 through 128 characters and contain only letters, digits, dot, underscore, or hyphen, beginning with a letter.");
        }
        if (!names.Add(name)) throw new ArgumentException($"Redaction rule and region names must be unique; '{name}' is duplicated.");

        static bool IsRecipeNameStart(char value) => value is >= 'A' and <= 'Z' or >= 'a' and <= 'z';
        static bool IsRecipeNameCharacter(char value) => IsRecipeNameStart(value) || value is >= '0' and <= '9' or '.' or '_' or '-';
    }

    private static void ValidateDecisions(PdfRedactionDecisionManifest decisions, string sourceSha, string recipeSha, IReadOnlyList<PdfRedactionWorkflowCandidate> candidates) {
        if (!string.Equals(decisions.Schema, PdfRedactionDecisionManifest.CurrentSchema, StringComparison.Ordinal)) throw new RedactionWorkflowException("Unsupported redaction decision schema.");
        if (!string.Equals(decisions.SourceSha256, sourceSha, StringComparison.Ordinal)) throw new RedactionWorkflowException("The reviewed decisions belong to different source PDF bytes.");
        if (!string.Equals(decisions.RecipeSha256, recipeSha, StringComparison.Ordinal)) throw new RedactionWorkflowException("The reviewed decisions belong to a different recipe revision.");
        if (decisions.ApprovedCandidateIds is null || decisions.RejectedCandidateIds is null) throw new RedactionWorkflowException("Decision collections cannot be null.");
        var approved = new HashSet<string>(decisions.ApprovedCandidateIds, StringComparer.Ordinal);
        var rejected = new HashSet<string>(decisions.RejectedCandidateIds, StringComparer.Ordinal);
        if (approved.Count != decisions.ApprovedCandidateIds.Count || rejected.Count != decisions.RejectedCandidateIds.Count) throw new RedactionWorkflowException("Decision manifests cannot contain duplicate candidate ids.");
        if (approved.Overlaps(rejected)) throw new RedactionWorkflowException("A redaction candidate cannot be both approved and rejected.");
        var expected = new HashSet<string>(candidates.Select(static candidate => candidate.Id), StringComparer.Ordinal);
        var decided = new HashSet<string>(approved, StringComparer.Ordinal); decided.UnionWith(rejected);
        if (!expected.SetEquals(decided)) throw new RedactionWorkflowException("The decision manifest must explicitly approve or reject every current candidate and cannot contain stale candidate ids.");
    }

    private static PdfRedactionWorkflowEvidence CreateEvidence(string sourceSha, string outputSha, string recipeSha, PdfRedactionWorkflowRequest request, CandidatePlan candidates, PdfRedactionEvidenceReport report, int ocrResidualCount, RedactionSignatureEvidence signature, IReadOnlyList<string> externalValidators) =>
        new(sourceSha, outputSha, recipeSha, request.Decisions!.ApprovedCandidateIds.Count, request.Decisions.RejectedCandidateIds.Count, report.VerifiedAbsentCount, report.ResidualCount + ocrResidualCount, report.InconclusiveCount, report.IsVerified && ocrResidualCount == 0, report.AffectedPageNumbers, report.Verification.Issues.Select(static issue => new PdfRedactionEvidenceIssue(issue.Feature)).Concat(ocrResidualCount == 0 ? Array.Empty<PdfRedactionEvidenceIssue>() : new[] { new PdfRedactionEvidenceIssue("OcrRedactionResidual") }).ToArray(), request.Recipe.EncryptedDocumentPolicy.ToString(), candidates.OcrUsed, candidates.Candidates.Where(static item => item.Provider is not null).Select(static item => item.Provider!).Distinct(StringComparer.Ordinal).ToArray(), candidates.OcrUsed, ocrResidualCount, signature.SourceCount, signature.OutputCount, request.Recipe.SignaturePolicy.ToString(), signature.SignerName, signature.CryptographicallyVerified, externalValidators);

    private static PdfRedactionWorkflowEvidence CreateVerificationEvidence(string sourceSha, string outputSha, string recipeSha, PdfRedactionWorkflowRequest request, CandidatePlan candidates, PdfRedactionPlan plan, PdfRedactionVerificationReport report, int ocrResidualCount, RedactionSignatureEvidence signature, IReadOnlyList<string> externalValidators) =>
        new(sourceSha, outputSha, recipeSha, request.Decisions!.ApprovedCandidateIds.Count, request.Decisions.RejectedCandidateIds.Count, report.IsVerified && ocrResidualCount == 0 ? plan.Matches.Count(static match => match.RequiresRemoval) : 0, report.Issues.Count(static issue => issue.Feature == "RedactionPlanResidual") + ocrResidualCount, report.IsVerified ? 0 : plan.Matches.Count(static match => match.RequiresRemoval), report.IsVerified && ocrResidualCount == 0, plan.Areas.Select(static area => area.PageNumber).Distinct().OrderBy(static page => page).ToArray(), report.Issues.Select(static issue => new PdfRedactionEvidenceIssue(issue.Feature)).Concat(ocrResidualCount == 0 ? Array.Empty<PdfRedactionEvidenceIssue>() : new[] { new PdfRedactionEvidenceIssue("OcrRedactionResidual") }).ToArray(), request.Recipe.EncryptedDocumentPolicy.ToString(), candidates.OcrUsed, candidates.Candidates.Where(static item => item.Provider is not null).Select(static item => item.Provider!).Distinct(StringComparer.Ordinal).ToArray(), candidates.OcrUsed, ocrResidualCount, signature.SourceCount, signature.OutputCount, request.Recipe.SignaturePolicy.ToString(), signature.SignerName, signature.CryptographicallyVerified, externalValidators);

    private static PdfRedactionWorkflowEvidence CreateEmptyEvidence(string sourceSha, string outputSha, string recipeSha, PdfRedactionWorkflowRequest request, CandidatePlan candidates, string encryptionPolicy, RedactionSignatureEvidence signature, IReadOnlyList<string> externalValidators) =>
        new(sourceSha, outputSha, recipeSha, 0, request.Decisions!.RejectedCandidateIds.Count, 0, 0, 0, true, Array.Empty<int>(), Array.Empty<PdfRedactionEvidenceIssue>(), encryptionPolicy, candidates.OcrUsed, candidates.Candidates.Where(static item => item.Provider is not null).Select(static item => item.Provider!).Distinct(StringComparer.Ordinal).ToArray(), sourceSignatureCount: signature.SourceCount, outputSignatureCount: signature.OutputCount, signaturePolicy: request.Recipe.SignaturePolicy.ToString(), outputSigner: signature.SignerName, signatureCryptographicallyVerified: signature.CryptographicallyVerified, externalValidators: externalValidators);

    private static async Task<int> CountOcrResidualsAsync(PdfDocument output, PdfRedactionWorkflowRequest request, IReadOnlyList<PdfRedactionArea> approvedAreas, CancellationToken cancellationToken) {
        int residualCount = 0;
        int discoveredCount = 0;
        foreach (PdfRedactionRule rule in request.Recipe.Rules.Where(static rule => rule.Kind is PdfRedactionRuleKind.Literal or PdfRedactionRuleKind.Regex)) {
            int remaining = request.Limits.MaxCandidates - discoveredCount;
            PdfRedactionSearchOptions search = BuildSearchOptions(request.Recipe, rule, Math.Max(1, remaining));
            PdfOcrRedactionSearchResult post = await output.SearchRedactionCandidatesWithOcrAsync(request.OcrEngine!, search, request.OcrOptions, cancellationToken).ConfigureAwait(false);
            if (post.Candidates.Count > remaining) throw new RedactionWorkflowException($"Post-rewrite OCR discovery exceeded the configured {request.Limits.MaxCandidates}-candidate limit.");
            discoveredCount += post.Candidates.Count;
            residualCount += post.Candidates.Count(candidate => approvedAreas.Any(area =>
                area.PageNumber == candidate.Area.PageNumber &&
                area.IntersectsRectangle(candidate.Area.X, candidate.Area.Y, candidate.Area.Width, candidate.Area.Height)));
        }
        return residualCount;
    }

    private static PdfLoadOptions GetOutputLoadOptions(PdfRedactionWorkflowRequest request) {
        string? password = request.Recipe.EncryptedDocumentPolicy == PdfRedactionEncryptedDocumentPolicy.DecryptAndReencrypt
            ? request.OutputEncryption?.OwnerPassword ?? request.OutputEncryption?.UserPassword
            : null;
        return CreateRedactionLoadOptions(request, password);
    }

    // Files are checked against the request's limits as they are read, so the PDF reader accepts what those allow.
    private static PdfLoadOptions CreateRedactionLoadOptions(PdfRedactionWorkflowRequest request, string? password = null) => new() {
        Password = password,
        MaxInputBytes = Math.Max(PdfLoadOptions.Default.MaxInputBytes, Math.Max(request.Limits.MaxInputBytes, request.Limits.MaxOutputBytes))
    };

    private static void ValidateFinalArtifactEncryptionPolicy(byte[] output, PdfRedactionWorkflowRequest request, PdfLoadOptions outputOptions, CancellationToken cancellationToken) {
        PdfDocumentPreflight preflight = PdfInspector.Preflight(output, outputOptions, cancellationToken);
        bool expectedEncryption = request.Recipe.EncryptedDocumentPolicy == PdfRedactionEncryptedDocumentPolicy.DecryptAndReencrypt;
        if (preflight.Probe.HasEncryption != expectedEncryption || expectedEncryption && !preflight.Probe.Security.HasOwnerAuthorization) {
            throw new RedactionWorkflowException("The final artifact does not satisfy the selected authenticated encrypted-document policy.");
        }
        if (!expectedEncryption) return;
        PdfStandardEncryptionOptions expected = request.OutputEncryption!;
        (int version, int revision, int length) = expected.Algorithm switch {
            PdfStandardEncryptionAlgorithm.Aes256 => (5, 6, 256),
            PdfStandardEncryptionAlgorithm.Aes128 => (4, 4, 128),
            PdfStandardEncryptionAlgorithm.LegacyRc4 => (2, 3, 128),
            _ => throw new ArgumentException("Output encryption algorithm is not defined.")
        };
        PdfDocumentSecurityInfo actual = preflight.Probe.Security;
        if (!string.Equals(actual.EncryptionFilter, "Standard", StringComparison.Ordinal) ||
            actual.EncryptionVersion != version || actual.EncryptionRevision != revision || actual.EncryptionLengthBits != length ||
            actual.AllowedStandardPermissions != expected.AllowedPermissions || actual.EncryptMetadata != expected.EncryptMetadata) {
            throw new RedactionWorkflowException("The final artifact encryption algorithm, permissions, or metadata policy differs from the requested output protection contract.");
        }
    }

    private static bool IsSha256(string value) {
        if (value.Length != 64) return false;
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (!((character >= '0' && character <= '9') || (character >= 'a' && character <= 'f') || (character >= 'A' && character <= 'F'))) return false;
        }
        return true;
    }

    private static PreparedRedactionResult CreatePreparedResult(PdfRedactionWorkflowResult result, PdfRedactionWorkflowRequest request, byte[]? outputBytes) {
        var files = new List<PreparedFile>();
        if (outputBytes is not null && request.OutputPath is not null) files.Add(new PreparedFile(Path.GetFullPath(request.OutputPath), outputBytes, request.PhysicalOutputPublicationPath));
        if (!(request.EvidencePath == null || string.IsNullOrWhiteSpace(request.EvidencePath))) {
            byte[] evidenceBytes = JsonSerializer.SerializeToUtf8Bytes(
                new PdfRedactionWorkflowRecord(result),
                PdfRedactionWorkflowJsonContext.Default.PdfRedactionWorkflowRecord);
            if (evidenceBytes.LongLength > request.Limits.MaxEvidenceBytes) throw new RedactionWorkflowException("Privacy-safe redaction evidence exceeds the configured evidence-byte limit.");
            files.Add(new PreparedFile(Path.GetFullPath(request.EvidencePath), evidenceBytes, request.PhysicalEvidencePublicationPath));
        }
        return new PreparedRedactionResult(result, files);
    }

    private static PdfRedactionWorkflowResult FailedRedactionResult(PdfRedactionWorkflowRequest request, OfficeWorkflowStatus status, string summary, string code, OfficeDiagnosticSeverity severity, Exception? exception = null) =>
        new(request.Id, request.Mode, status, summary, string.Empty, string.Empty, Array.Empty<PdfRedactionWorkflowCandidate>(), null, null, null,
            new[] { WorkflowDiagnostics.Create(code, SafeFailureMessage(exception, summary), severity, "redaction", exception is null ? null : new Dictionary<string, string> { ["exceptionType"] = exception.GetType().Name }) });

    private static string SafeFailureMessage(Exception? exception, string fallback) => exception switch {
        null => fallback,
        RedactionWorkflowException => exception.Message,
        OperationCanceledException => fallback,
        _ => fallback + " The privacy-safe result omits detailed exception text; inspect the exception type and host logs."
    };

    private static async Task<byte[]> ReadFileBoundedAsync(string path, long maximumBytes, CancellationToken cancellationToken,
        string? physicalRoot = null) {
        using FileStream input = physicalRoot is null
            ? new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81_920, FileOptions.Asynchronous | FileOptions.SequentialScan)
            : OfficeWorkflowPathIdentity.OpenRegularFileForRead(path, physicalRoot, 81_920);
        if (input.Length > maximumBytes) throw new RedactionWorkflowException($"Input is {input.Length} bytes, above the configured {maximumBytes}-byte limit.");
        using var output = new MemoryStream();
        byte[] buffer = new byte[81_920];
        long total = 0;
        while (true) {
            int read = await input.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false);
            if (read == 0) break;
            total = checked(total + read);
            if (total > maximumBytes) throw new RedactionWorkflowException("Input grew above the configured limit while being read.");
            output.Write(buffer, 0, read);
        }
        return output.ToArray();
    }

    private static string ComputeRecipeSha256(PdfRedactionRecipe recipe) => ComputeSha256(JsonSerializer.SerializeToUtf8Bytes(
        recipe,
        PdfRedactionWorkflowJsonContext.Default.PdfRedactionRecipe));
    private static string ComputeSha256(byte[] bytes) => OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(bytes)).ToLowerInvariant();
    private static string ComputeCandidateId(string sourceSha, string origin, IReadOnlyList<PdfRedactionArea> areas) {
        var identity = new StringBuilder(sourceSha).Append('|').Append(origin);
        foreach (PdfRedactionArea area in areas) {
            identity.Append('|').Append(area.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture))
                .Append('|').Append(area.X.ToString("R", System.Globalization.CultureInfo.InvariantCulture))
                .Append('|').Append(area.Y.ToString("R", System.Globalization.CultureInfo.InvariantCulture))
                .Append('|').Append(area.Width.ToString("R", System.Globalization.CultureInfo.InvariantCulture))
                .Append('|').Append(area.Height.ToString("R", System.Globalization.CultureInfo.InvariantCulture))
                .Append('|').Append(area.Label ?? string.Empty);
            if (area.ExactGeometry is PdfRedactionGeometry geometry) {
                identity.Append('|').Append(geometry.Kind).Append('|')
                    .Append(geometry.StrokeWidth.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
                foreach (PdfRedactionPoint point in geometry.Points) {
                    identity.Append('|').Append(point.X.ToString("R", System.Globalization.CultureInfo.InvariantCulture))
                        .Append(',').Append(point.Y.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
                }
            }
        }
        return ComputeSha256(Encoding.UTF8.GetBytes(identity.ToString()));
    }
    private static string? NormalizeOptionalPath(string? path) => (path == null || string.IsNullOrWhiteSpace(path)) ? null : Path.GetFullPath(path);

    private static long GetMaximumPreparedBytes(PdfRedactionWorkflowRequest request) {
        long maximum = 0;
        if (request.Mode == PdfRedactionWorkflowMode.ApplyAndVerify && request.OutputPath is not null) maximum = checked(maximum + request.Limits.MaxOutputBytes);
        if (request.EvidencePath is not null) maximum = checked(maximum + request.Limits.MaxEvidenceBytes);
        if (maximum > request.Limits.MaxBatchPreparedBytes) {
            throw new RedactionWorkflowException("An item\'s configured output and evidence ceilings exceed the atomic batch prepared-byte budget.");
        }
        return maximum;
    }

    private static void DisposeReservations(IEnumerable<PreparedByteReservation?> reservations) {
        foreach (PreparedByteReservation? reservation in reservations) reservation?.Dispose();
    }

    private static PdfRedactionWorkflowResult MarkNotPublished(PdfRedactionWorkflowResult result, OfficeWorkflowStatus status, string summary, Exception? exception = null) {
        var diagnostics = result.Diagnostics.Concat(new[] {
            WorkflowDiagnostics.Create("RedactionBatchNotPublished", SafeFailureMessage(exception, summary),
                status == OfficeWorkflowStatus.Canceled ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Error,
                "redaction",
                exception is null ? null : new Dictionary<string, string> { ["exceptionType"] = exception.GetType().Name })
        }).ToArray();
        return new PdfRedactionWorkflowResult(result.RequestId, result.Mode, status, summary, result.SourceSha256, result.RecipeSha256, result.Candidates, null, null, null, diagnostics);
    }

    private static PdfRedactionWorkflowResult MarkPublishedWithCleanupFailure(PdfRedactionWorkflowResult result, Exception exception) {
        const string summary = "The artifact was published, but prior-destination rollback data could not be removed. Host cleanup is required.";
        var diagnostics = result.Diagnostics.Concat(new[] {
            WorkflowDiagnostics.Create("RedactionRollbackCleanupFailed", SafeFailureMessage(exception, summary), OfficeDiagnosticSeverity.Error, "redaction",
                new Dictionary<string, string> { ["exceptionType"] = exception.GetType().Name })
        }).ToArray();
        return new PdfRedactionWorkflowResult(result.RequestId, result.Mode, OfficeWorkflowStatus.Failed, summary, result.SourceSha256, result.RecipeSha256, result.Candidates, result.OutputPath, result.EvidencePath, result.Evidence, diagnostics);
    }

    private static void EnsureUniqueDestinations(IReadOnlyList<PreparedFile> files) {
        for (int left = 0; left < files.Count; left++) {
            for (int right = left + 1; right < files.Count; right++) {
                if (OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(files[left].Path, files[right].Path) ||
                    OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(
                        files[left].PublicationPath ?? files[left].Path,
                        files[right].PublicationPath ?? files[right].Path)) {
                    throw new RedactionWorkflowException("Atomic batch output and evidence destinations must be unique.");
                }
            }
        }
    }

    private static void EnsureDestinationsDoNotReplaceReviewedInputs(IReadOnlyList<PreparedFile> files, IReadOnlyList<PdfRedactionWorkflowRequest> requests) {
        foreach (PreparedFile file in files) {
            foreach (PdfRedactionWorkflowRequest request in requests) {
                string publicationPath = file.PublicationPath ?? file.Path;
                bool replacesSource = OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(file.Path, request.InputPath) ||
                    OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(publicationPath, request.InputPath);
                bool replacesVerifiedOutput = request.Mode == PdfRedactionWorkflowMode.VerifyExistingOutput &&
                    request.OutputPath is not null &&
                    (OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(file.Path, request.OutputPath) ||
                     OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(publicationPath, request.OutputPath));
                bool replacesProtectedInput = request.ProtectedInputPaths.Any(path =>
                    OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(file.Path, path) ||
                    OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(publicationPath, path));
                if (replacesSource || replacesVerifiedOutput || replacesProtectedInput) {
                    throw new RedactionWorkflowException("Atomic batch destinations cannot replace any source or existing output inspected by the batch.");
                }
            }
        }
    }

    private static void PublishPreparedFiles(IReadOnlyList<PreparedFile> files, OfficeFileConflictPolicy conflictPolicy, CancellationToken cancellationToken) {
        EnsureUniqueDestinations(files);
        var staged = new List<(OfficeWorkflowPublicationDirectory Directory, string Temp, string Destination)>(files.Count);
        var published = new List<(OfficeWorkflowPublicationDirectory Directory, string Destination, string? Backup, bool DestinationPublished)>(files.Count);
        var openedDirectories = new List<OfficeWorkflowPublicationDirectory>(files.Count);
        bool committed = false;
        try {
            foreach (PreparedFile file in files) {
                cancellationToken.ThrowIfCancellationRequested();
                string publicationPath = file.PublicationPath ?? Path.Combine(
                    OfficeWorkflowPathIdentity.ResolvePhysicalPath(Path.GetDirectoryName(file.Path)!),
                    Path.GetFileName(file.Path));
                OfficeWorkflowPublicationDirectory directory = OfficeWorkflowPublicationDirectory.Open(publicationPath);
                openedDirectories.Add(directory);
                string destination = Path.GetFileName(publicationPath);
                string temp = ".officeimo-" + Guid.NewGuid().ToString("N") + ".tmp";
                staged.Add((directory, temp, destination));
                directory.WriteNew(temp, file.Bytes);
            }
            foreach ((OfficeWorkflowPublicationDirectory directory, string temp, string destination) in staged) {
                cancellationToken.ThrowIfCancellationRequested();
                if (conflictPolicy == OfficeFileConflictPolicy.Fail) {
                    directory.MoveNoReplace(temp, destination);
                    published.Add((directory, destination, null, true));
                    continue;
                }
                if (conflictPolicy != OfficeFileConflictPolicy.Replace)
                    throw new NotSupportedException("Redaction transaction publication requires Fail or Replace conflict policy.");
                string backup = ".officeimo-" + Guid.NewGuid().ToString("N") + ".rollback";
                string? movedBackup = directory.TryBackup(destination, backup) ? backup : null;
                published.Add((directory, destination, movedBackup, false));
                directory.MoveNoReplace(temp, destination);
                published[published.Count - 1] = (directory, destination, movedBackup, true);
            }
            committed = true;
        } catch {
            var rollbackFailures = new List<Exception>();
            for (int index = published.Count - 1; index >= 0; index--) {
                (OfficeWorkflowPublicationDirectory directory, string destination, string? backup, bool destinationPublished) = published[index];
                try {
                    if (destinationPublished) directory.DeleteIfExists(destination);
                    if (backup is not null) directory.MoveNoReplace(backup, destination);
                } catch (Exception rollbackException) when (rollbackException is IOException or UnauthorizedAccessException) {
                    rollbackFailures.Add(rollbackException);
                }
            }
            if (rollbackFailures.Count > 0) throw new AggregateException("Redaction publication failed and one or more destinations require recovery from their .rollback sibling files.", rollbackFailures);
            throw;
        } finally {
            try {
                foreach ((OfficeWorkflowPublicationDirectory directory, string temp, _) in staged)
                    directory.DeleteIfExists(temp);
                if (committed) {
                    var cleanupFailures = new List<Exception>();
                    foreach ((OfficeWorkflowPublicationDirectory directory, _, string? backup, _) in published) {
                        if (backup is null) continue;
                        try { directory.DeleteIfExists(backup); } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) { cleanupFailures.Add(exception); }
                    }
                    if (cleanupFailures.Count > 0) throw new RedactionBackupCleanupException(cleanupFailures);
                }
            } finally {
                foreach (OfficeWorkflowPublicationDirectory directory in openedDirectories) directory.Dispose();
            }
        }
    }

    private sealed record CandidateOrigin(string Origin, string RuleName, PdfRedactionContentScope ContentScope, PdfRedactionAppearanceMode AppearanceMode, double? Confidence, string? Provider, string? Model, string? Language);
    private sealed class RedactionWorkflowException : InvalidOperationException { internal RedactionWorkflowException(string message) : base(message) { } }
    private sealed class RedactionBackupCleanupException : IOException {
        internal RedactionBackupCleanupException(IReadOnlyCollection<Exception> failures)
            : base($"{failures.Count} rollback file(s) could not be removed after publication.", failures.FirstOrDefault()) { }
    }

    private sealed record CandidatePlan(IReadOnlyList<IReadOnlyList<PdfRedactionArea>> CandidateAreas, IReadOnlyList<PdfRedactionWorkflowCandidate> Candidates, IReadOnlyList<OfficeDiagnostic> Diagnostics, bool OcrUsed) {
        internal int AreaCount => CandidateAreas.Sum(static areas => areas.Count);
    }
    private sealed record PreparedFile(string Path, byte[] Bytes, string? PublicationPath = null);
    private sealed record PreparedRedactionResult(PdfRedactionWorkflowResult Result, IReadOnlyList<PreparedFile> Files);
}
