using OfficeIMO.Internal;
using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Email;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Markdown;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>
/// Runs bounded local conversion and PDF health workflows and publishes validated artifacts atomically.
/// </summary>
public sealed partial class OfficeWorkflowRunner : IOfficeWorkflowRunner {
    /// <summary>Maximum number of requests accepted by one sequential batch.</summary>
    public static int MaxBatchRequestCount => 250;

    /// <summary>Runs one workflow request.</summary>
    public Task<OfficeWorkflowResult> RunAsync(
        OfficeWorkflowRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        return RunPreparedAsync(PrepareRequest(request), progress, cancellationToken);
    }

    private async Task<OfficeWorkflowResult> RunPreparedAsync(
        PreparedRequest prepared,
        IProgress<OfficeWorkflowProgress>? progress,
        CancellationToken cancellationToken) {
        var stopwatch = Stopwatch.StartNew();
        var diagnostics = new List<OfficeDiagnostic>();
        long inputBytes = 0;
        string? stagingPath = null;
        string? providerStagingDirectory = null;
        WorkflowFailureStage failureStage = WorkflowFailureStage.Validation;
        ValidatedRequest? validated = prepared.Validated;
        OperationArtifact? artifact = null;
        var inputs = new WorkflowInputSnapshots();

        try {
            if (prepared.ValidationException != null) throw prepared.ValidationException;
            if (validated == null) {
                throw new InvalidOperationException("The prepared workflow request is missing validated data.");
            }
            failureStage = WorkflowFailureStage.Input;
            Report(progress, validated.Id, "validate", "Validating input and workflow limits", 0.05D);
            cancellationToken.ThrowIfCancellationRequested();
            IOfficeStagingGuard? stagingGuard = validated.PublicationGuard as IOfficeStagingGuard;
            bool accessConversion = IsAccessConversion(validated);
            if (accessConversion) validated = PrepareAccessInput(validated);
            using var offlineDatabase = accessConversion
                ? await OfflineAccessGuard.OpenAsync(validated, cancellationToken).ConfigureAwait(false) : null;
            validated = await inputs.CaptureAsync(validated, cancellationToken).ConfigureAwait(false);
            offlineDatabase?.CheckSource();
            if (accessConversion) validated = validated with {
                PublicationGuard = new AccessPublicationGuard(validated.PublicationGuard, offlineDatabase)
            };
            if (validated.Registration is not null || accessConversion) inputs.ReportSourceCapture(diagnostics);
            inputBytes = new FileInfo(validated.InputPath).Length;
            EnforceInputLimit(validated.InputPath, inputBytes, validated.Limits);
            if (validated.ComparisonPath is not null) {
                EnforceInputLimit(validated.ComparisonPath, new FileInfo(validated.ComparisonPath).Length, validated.Limits);
            }

            Report(progress, validated.Id, "execute", DescribeOperation(validated.Operation), 0.18D);
            failureStage = WorkflowFailureStage.Operation;
            artifact = await Task.Run(
                () => _execute(validated, diagnostics, cancellationToken),
                cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();

            if (artifact.Bytes is null && artifact.OutputStream is null) {
                await inputs.VerifyAsync(validated.Limits.MaxInputBytes, cancellationToken).ConfigureAwait(false);
                inputs.Dispose();
                Report(progress, validated.Id, "complete", "Workflow report is ready", 1D);
                return CreateResult(
                    validated,
                    OfficeWorkflowStatus.Completed,
                    outputPath: null,
                    inputBytes,
                    outputBytes: 0,
                    stopwatch.Elapsed,
                    artifact.Summary,
                    diagnostics,
                    artifact.HealthReport, artifact.SignatureReport, artifact.ConversionEvidence);
            }

            long outputBytes = artifact.Bytes?.LongLength ?? artifact.OutputStream!.Length;
            if (outputBytes > validated.Limits.MaxOutputBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", validated.Limits.MaxOutputBytes, message: $"Generated artifact is {outputBytes:N0} bytes, above the configured {validated.Limits.MaxOutputBytes:N0}-byte limit.");
            }

            EnsureVerifiedHealthArtifact(validated.Operation, artifact.HealthReport);

            cancellationToken.ThrowIfCancellationRequested();
            failureStage = WorkflowFailureStage.Output;
            string outputDirectory = validated.OutputStream is null ? Path.GetDirectoryName(validated.OutputPath!)!
                : providerStagingDirectory = OfficeIMO.Core.Internal.OfficeTemporaryDirectory.Create("officeimo-provider-output-");
            if (validated.OutputStream is null && stagingGuard is not null)
                await stagingGuard.EnsureStagingDirectoryAllowedAsync(outputDirectory, cancellationToken).ConfigureAwait(false);
            Directory.CreateDirectory(outputDirectory);
            if (validated.OutputStream is null && stagingGuard is not null)
                await stagingGuard.EnsureStagingDirectoryAllowedAsync(outputDirectory, cancellationToken).ConfigureAwait(false);
            stagingPath = Path.Combine(outputDirectory, ".officeimo-" + Guid.NewGuid().ToString("N") + ".tmp");
            if (artifact.OutputStream is { } outputStream) {
                using var stage = new FileStream(stagingPath, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                outputStream.Position = 0;
                await outputStream.CopyToAsync(stage, 81920, cancellationToken).ConfigureAwait(false);
                stage.Flush(flushToDisk: true);
            } else {
                await OfficeRuntimeCompatibility.WriteAllBytesAsync(stagingPath, artifact.Bytes!, cancellationToken).ConfigureAwait(false);
            }
            cancellationToken.ThrowIfCancellationRequested();

            Report(progress, validated.Id, "validate-output", "Reopening the staged artifact", 0.72D);
            await ValidateStagedArtifactAsync(
                stagingPath,
                validated.OutputStream?.Name ?? validated.OutputPath!,
                validated,
                cancellationToken).ConfigureAwait(false);
            diagnostics.Add(WorkflowDiagnostics.Create(
                global::OfficeIMO.OfficeDiagnosticCodes.ConversionOutputReopened,
                "The staged file was reopened successfully through its first-party OfficeIMO document API.",
                stage: "validate-output",
                details: new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["stagedBytes"] = new FileInfo(stagingPath).Length.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["format"] = Path.GetExtension(validated.OutputStream?.Name ?? validated.OutputPath!).ToLowerInvariant()
                }));
            cancellationToken.ThrowIfCancellationRequested();

            string outputSha256 = artifact.Bytes is { } bytes
                ? OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(bytes)).ToLowerInvariant()
                : (await OfficeIMO.Core.Internal.OfficeStreamPublication.ReadFingerprintAsync(
                    _ => Task.FromResult<Stream>(OpenStagedArtifact(stagingPath)), validated.Limits.MaxOutputBytes,
                    cancellationToken, nameof(OfficeOperationLimits.MaxOutputBytes)).ConfigureAwait(false)).ToLowerInvariant();
            Report(progress, validated.Id, "publish", "Publishing the validated artifact", 0.9D);
            inputs.Dispose();
            cancellationToken.ThrowIfCancellationRequested();
            if (validated.OutputStream is { } provider) {
                ProviderPublicationOutcome outcome = await PublishProviderArtifactAsync(stagingPath, validated.OutputPath!, provider,
                    validated.Limits.MaxOutputBytes, validated.PublicationGuard, () => {
                        File.Delete(stagingPath);
                        stagingPath = null;
                        Directory.Delete(providerStagingDirectory!, recursive: false);
                        providerStagingDirectory = null;
                    }, diagnostics, cancellationToken).ConfigureAwait(false);
                return new OfficeWorkflowResult(validated.Id, validated.Operation, outcome.Status,
                    outcome.Status is OfficeWorkflowStatus.Completed or OfficeWorkflowStatus.Canceled ? OfficeWorkflowFailureKind.None : OfficeWorkflowFailureKind.OutputFailed,
                    outcome.Status == OfficeWorkflowStatus.Completed ? outcome.PublishedLocation : null,
                    inputBytes, outcome.OutputBytes, stopwatch.Elapsed, outcome.Summary, diagnostics, artifact.HealthReport, outcome.Recovery, artifact.SignatureReport, artifact.ConversionEvidence,
                    outcome.Status == OfficeWorkflowStatus.Completed ? outputSha256 : null);
            }
            string publishedPath = await PublishAsync(stagingPath, validated.OutputPath!, validated.FileConflict,
                validated.PublicationGuard, cancellationToken).ConfigureAwait(false);
            stagingPath = null;
            diagnostics.Add(WorkflowDiagnostics.Create(
                "AtomicPublication",
                "The artifact was staged in the destination directory and published with one filesystem move.",
                stage: "publish"));
            Report(progress, validated.Id, "complete", "Workflow completed", 1D);
            return CreateResult(
                validated,
                OfficeWorkflowStatus.Completed,
                publishedPath,
                inputBytes,
                outputBytes,
                stopwatch.Elapsed,
                artifact.Summary,
                diagnostics,
                artifact.HealthReport, artifact.SignatureReport, artifact.ConversionEvidence, outputSha256);
        } catch (OperationCanceledException error) when (cancellationToken.IsCancellationRequested) {
            OfficeWorkflowConversionEvidence? cancelledConversionEvidence = (error as WorkflowConversionCancellationException)?.Evidence
                ?? artifact?.ConversionEvidence;
            if (error is WorkflowConversionCancellationException { DiagnosticsAdded: false } cancelled)
                AddConversionDiagnostics(cancelledConversionEvidence!, diagnostics, cancelled.ImportDiagnosticSources);
            ReportInputStagingCleanupFailure(error, diagnostics);
            inputs.Cleanup(diagnostics);
            diagnostics.Add(WorkflowDiagnostics.Create(
                "Cancelled",
                "The workflow was cancelled before publication; no staged artifact was retained.",
                OfficeDiagnosticSeverity.Information,
                "cancel"));
            return new OfficeWorkflowResult(
                validated?.Id ?? prepared.Id,
                validated?.Operation ?? prepared.Operation,
                OfficeWorkflowStatus.Canceled,
                OfficeWorkflowFailureKind.None,
                outputPath: null,
                inputBytes,
                outputBytes: 0,
                stopwatch.Elapsed,
                "Cancelled",
                diagnostics,
                healthReport: artifact?.HealthReport,
                signatureReport: artifact?.SignatureReport,
                conversionEvidence: cancelledConversionEvidence);
        } catch (Exception ex) when (ex is not OutOfMemoryException and not StackOverflowException) {
            Exception failure = ex is WorkflowConversionFailureException ? ex.InnerException! : ex;
            AddImageCodecDiagnostic(failure, diagnostics, failureStage);
            ReportInputStagingCleanupFailure(failure, diagnostics);
            inputs.Cleanup(diagnostics);
            OfficeWorkflowConversionEvidence? failedConversionEvidence = (ex as WorkflowConversionFailureException)?.Evidence
                ?? artifact?.ConversionEvidence;
            if (failedConversionEvidence != null && ex is WorkflowConversionFailureException { DiagnosticsAdded: false } failed)
                AddConversionDiagnostics(failedConversionEvidence, diagnostics, failed.ImportDiagnosticSources);
            diagnostics.Add(WorkflowDiagnostics.Create(
                "WorkflowFailed",
                ex.Message,
                OfficeDiagnosticSeverity.Error,
                GetDiagnosticStage(failureStage),
                failure is OfficePasswordException password
                    ? new Dictionary<string, string>(StringComparer.Ordinal) {
                        ["exceptionType"] = failure.GetType().Name,
                        ["passwordReason"] = password.Reason.ToString()
                    }
                    : new Dictionary<string, string>(StringComparer.Ordinal) {
                        ["exceptionType"] = failure.GetType().Name
                    }));
            return new OfficeWorkflowResult(
                validated?.Id ?? prepared.Id,
                validated?.Operation ?? prepared.Operation,
                OfficeWorkflowStatus.Failed,
                ClassifyFailure(failure, failureStage),
                outputPath: null,
                inputBytes,
                outputBytes: 0,
                stopwatch.Elapsed,
                "Workflow failed: " + ex.Message,
                diagnostics,
                healthReport: artifact?.HealthReport,
                signatureReport: artifact?.SignatureReport,
                conversionEvidence: failedConversionEvidence,
                failure: failure);
        } finally {
            artifact?.OutputStream?.Dispose();
            if (stagingPath is not null) TryDelete(stagingPath);
            if (providerStagingDirectory is not null) TryDeleteDirectory(providerStagingDirectory);
            inputs.Cleanup(diagnostics);
        }
    }

    private static OperationArtifact Execute(
        ValidatedRequest request,
        List<OfficeDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return request.Operation switch {
            OfficeWorkflowOperation.AnalyzeWordImages or OfficeWorkflowOperation.OptimizeWordImages => OptimizeWordImages(request, diagnostics, cancellationToken),
            OfficeWorkflowOperation.ScanCleanup => CleanScan(request, diagnostics, cancellationToken),
            OfficeWorkflowOperation.SignPdf => SignPdf(request, cancellationToken),
            OfficeWorkflowOperation.ConvertToPdfA => ConvertToPdfA(request, diagnostics, cancellationToken),
            OfficeWorkflowOperation.ProtectPdf or OfficeWorkflowOperation.RemovePdfProtection => ChangeProtection(request, cancellationToken),
            OfficeWorkflowOperation.ExtractPages => ExtractPages(request, cancellationToken),
            OfficeWorkflowOperation.AddPageNumbers or OfficeWorkflowOperation.AddWatermark or OfficeWorkflowOperation.CropPages => EditPages(request, cancellationToken),
            OfficeWorkflowOperation.Convert => Convert(request, diagnostics, cancellationToken),
            OfficeWorkflowOperation.Inspect => Inspect(request, cancellationToken),
            OfficeWorkflowOperation.Compare => Compare(request, cancellationToken),
            OfficeWorkflowOperation.Optimize => Optimize(request, diagnostics, cancellationToken),
            OfficeWorkflowOperation.RepairPlan => RepairPlan(request, cancellationToken),
            OfficeWorkflowOperation.Repair => Repair(request, diagnostics, cancellationToken),
            OfficeWorkflowOperation.Sanitize => Sanitize(request, diagnostics, cancellationToken),
            _ => throw new ArgumentOutOfRangeException(nameof(request.Operation), request.Operation, "Unsupported workflow operation.")
        };
    }

    private static OperationArtifact Inspect(ValidatedRequest request, CancellationToken cancellationToken) {
        byte[] input = ReadInput(request.InputPath, request.Limits, cancellationToken);
        PdfHealthSnapshot before = CreateHealthSnapshot(input, request.PdfLoadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        var report = new PdfHealthReport(
            OfficeWorkflowOperation.Inspect,
            before,
            after: null,
            before.CanRead ? "PDF inspection completed." : "PDF inspection found read blockers.",
            before.CanRead);
        return new OperationArtifact(null, report.Summary, report);
    }

    private static OperationArtifact Compare(ValidatedRequest request, CancellationToken cancellationToken) {
        byte[] expected = ReadInput(request.InputPath, request.Limits, cancellationToken);
        byte[] actual = ReadInput(request.ComparisonPath!, request.Limits, cancellationToken);
        PdfHealthSnapshot before = CreateHealthSnapshot(expected, request.PdfLoadOptions, cancellationToken);
        PdfHealthSnapshot after = CreateHealthSnapshot(actual, request.ComparisonPdfLoadOptions, cancellationToken);
        // The comparer admits both documents before resolving selectors. Retained PNGs
        // and the final UTF-8 gallery are bounded separately by their canonical owners.
        var comparisonOptions = new PdfVisualComparisonOptions {
            ExpectedPages = request.ComparisonExpectedPages,
            ActualPages = request.ComparisonActualPages,
            MaxTotalOutputBytes = request.Limits.MaxOutputBytes
        };
        PdfVisualComparisonReport comparison;
        try {
            comparison = PdfVisualComparer.Compare(
                expected,
                actual,
                options: comparisonOptions,
                expectedReadOptions: request.PdfLoadOptions,
                actualReadOptions: request.ComparisonPdfLoadOptions,
                cancellationToken: cancellationToken);
        } catch (OfficeLimitExceededException exception) when (PdfReadLimit.IsRenderOutput(exception) &&
            exception.LimitName == nameof(comparisonOptions.MaxTotalOutputBytes)) {
            // The request sets this limit as its output limit.
            throw PdfReadLimit.RenderOutputExceeded(nameof(request.Limits.MaxOutputBytes), exception.Limit, exception.Actual);
        }
        var metrics = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["expectedTotalPages"] = comparison.ExpectedPageCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["actualTotalPages"] = comparison.ActualPageCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["expectedSelectedPageCount"] = comparison.ExpectedPageNumbers.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["actualSelectedPageCount"] = comparison.ActualPageNumbers.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["expectedSelectedPages"] = string.Join(",", comparison.ExpectedPageNumbers),
            ["actualSelectedPages"] = string.Join(",", comparison.ActualPageNumbers),
            ["unmatchedExpectedPages"] = string.Join(",", comparison.UnmatchedExpectedPageNumbers),
            ["unmatchedActualPages"] = string.Join(",", comparison.UnmatchedActualPageNumbers),
            ["expectedSha256"] = comparison.ExpectedSha256,
            ["actualSha256"] = comparison.ActualSha256,
            ["pagesCompared"] = comparison.Pages.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["differentPages"] = comparison.DifferentPageCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["incompletePages"] = comparison.IncompletePageCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["structuralDifferences"] = comparison.StructuralDifferences.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)
        };
        string summary = comparison.IsMatch
            ? "The compared page pairs match within managed rendering thresholds. Pages outside the selected scope were not compared."
            : comparison.HasDifferences
                ? "The selected page sequences differ; review the ordinal rendered comparison gallery. No semantic or moved-page alignment is inferred."
                : "The comparison is incomplete; review the rendering limitations in the gallery.";
        var report = new PdfHealthReport(
            OfficeWorkflowOperation.Compare,
            before,
            after,
            summary,
            comparison.IsMatch,
            metrics);
        byte[]? gallery = request.OutputPath is null
            ? null
            : EncodeUtf8Bounded(
                comparison.ToHtmlGallery(
                    "OfficeIMO document comparison",
                    request.Limits.MaxOutputBytes,
                    cancellationToken),
                request.Limits.MaxOutputBytes);
        return new OperationArtifact(gallery, summary, report);
    }

    private static OperationArtifact Optimize(
        ValidatedRequest request,
        List<OfficeDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        byte[] input = ReadInput(request.InputPath, request.Limits, cancellationToken);
        PdfHealthSnapshot before = CreateHealthSnapshot(input, request.PdfLoadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOptimizationOptions options = PdfOptimizationOptions.Create(ToOptimizationProfile(request.OutputProfile));
        options.MaxOutputBytes = request.Limits.MaxOutputBytes;
        PdfOptimizationActionResult optimization = PdfDocument.Load(input, request.PdfLoadOptions)
            .Optimization.Apply(options, cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (!optimization.PreservationReport.IsPreserved) {
            throw new InvalidOperationException("Lossless optimization preservation verification failed; no artifact will be published.");
        }
        byte[] output = optimization.Bytes;
        PdfHealthSnapshot after = CreateHealthSnapshot(output, request.OutputPdfLoadOptions, cancellationToken);
        var metrics = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["originalBytes"] = optimization.OriginalLengthBytes.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["candidateBytes"] = optimization.CandidateLengthBytes.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["returnedBytes"] = optimization.OptimizedLengthBytes.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["savedBytes"] = optimization.SavedBytes.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["actions"] = optimization.ActionCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["returnedOriginal"] = optimization.ReturnedOriginal.ToString()
        };
        diagnostics.Add(WorkflowDiagnostics.Create(
            "LosslessOptimization",
            optimization.ReturnedOriginal
                ? "The optimized candidate was not smaller, so the original bytes were retained."
                : $"Applied {optimization.ActionCount:N0} deterministic lossless optimization actions.",
            stage: "optimize",
            details: metrics));
        var report = new PdfHealthReport(
            OfficeWorkflowOperation.Optimize,
            before,
            after,
            optimization.ReturnedOriginal ? "The original was already the smaller lossless artifact." : $"Lossless optimization saved {optimization.SavedBytes:N0} bytes.",
            optimization.PreservationReport.IsPreserved,
            metrics);
        return new OperationArtifact(output, report.Summary, report);
    }

    private static OperationArtifact Repair(
        ValidatedRequest request,
        List<OfficeDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        byte[] input = ReadInput(request.InputPath, request.Limits, cancellationToken);
        PdfHealthSnapshot before = CreateHealthSnapshot(input, request.PdfLoadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfRepairArtifactResult repair = PdfRepairArtifact.Create(
            input,
            new PdfRepairArtifactOptions {
                MaxOutputBytes = request.Limits.MaxOutputBytes
            },
            request.PdfLoadOptions, cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (!repair.IsVerified) {
            throw new InvalidOperationException("Repair artifact verification failed; no artifact will be published.");
        }
        byte[] output = repair.ToBytes();
        PdfHealthSnapshot after = CreateHealthSnapshot(output, request.OutputPdfLoadOptions, cancellationToken);
        var metrics = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["recoveredDefects"] = repair.SourceRepairReport.RepairCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["detectedOnlyDefects"] = repair.SourceRepairReport.DetectionOnlyCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["strictOutputRepairs"] = repair.StrictOutputRepairReport.Diagnostics.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["preserved"] = repair.Preservation.IsPreserved.ToString()
        };
        diagnostics.Add(WorkflowDiagnostics.Create(
            "VerifiedRepair",
            $"Persisted {repair.SourceRepairReport.RepairCount:N0} explicitly recovered structural defect(s), then reopened the artifact in strict mode.",
            stage: "repair",
            details: metrics));
        var report = new PdfHealthReport(
            OfficeWorkflowOperation.Repair,
            before,
            after,
            $"Created a verified normalized PDF from {repair.SourceRepairReport.RepairCount:N0} recovered defect(s).",
            repair.IsVerified,
            metrics);
        return new OperationArtifact(output, report.Summary, report);
    }

    private static OperationArtifact RepairPlan(ValidatedRequest request, CancellationToken cancellationToken) {
        byte[] input = ReadInput(request.InputPath, request.Limits, cancellationToken);
        PdfHealthSnapshot before = CreateHealthSnapshot(input, request.PdfLoadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocument document = PdfDocument.Load(input, request.PdfLoadOptions);
        PdfAnalysisReport analysis = document.Analyze(PdfComplianceProfile.None, cancellationToken);
        PdfMutationPlan mutationPlan = document.PlanMutation(
            PdfMutationOperation.Optimize,
            fieldNames: null,
            options: null,
            executionPreference: PdfMutationExecutionPreference.Auto,
            cancellationToken: cancellationToken);
        PdfDocumentSecurityInfo security = analysis.Info.Security;
        bool hasProtectedSecurity = security.HasEncryption || security.HasSignatures ||
                                    security.HasDocMdpPermissions || security.HasUsageRights;
        bool canPersist = analysis.Repair.RepairCount > 0 &&
                          analysis.Repair.DetectionOnlyCount == 0 &&
                          mutationPlan.CanExecute &&
                          !hasProtectedSecurity;
        long? plannedOutputBytes = null;
        string feasibilityBlocker = string.Empty;
        if (canPersist) {
            try {
                PdfRepairArtifactResult feasibility = PdfRepairArtifact.Create(
                    input,
                    new PdfRepairArtifactOptions {
                        MaxOutputBytes = request.Limits.MaxOutputBytes
                    },
                    request.PdfLoadOptions, cancellationToken: cancellationToken);
                plannedOutputBytes = feasibility.OutputSizeBytes;
            } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
                throw;
            } catch (Exception ex) when (ex is not OutOfMemoryException and not StackOverflowException) {
                canPersist = false;
                feasibilityBlocker = ex.GetType().Name;
            }
        }
        string blockers = string.Join(",", mutationPlan.BlockerCodes);
        var metrics = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["recoveredDefects"] = analysis.Repair.RepairCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["detectedOnlyDefects"] = analysis.Repair.DetectionOnlyCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["canonicalMutationMode"] = mutationPlan.ExecutionMode.ToString(),
            ["canonicalBlockers"] = blockers,
            ["protectedSecurity"] = hasProtectedSecurity.ToString(),
            ["plannedOutputBytes"] = plannedOutputBytes?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty,
            ["repairArtifactFeasibilityBlocker"] = feasibilityBlocker,
            ["canCreateRepairArtifact"] = canPersist.ToString()
        };
        string summary = canPersist
            ? $"Repair plan is executable: {analysis.Repair.RepairCount:N0} recovered defect(s) can be persisted and verified."
            : analysis.Repair.RepairCount == 0
                ? "Repair plan is not needed: no recovered structural defects were reported."
                : "Repair plan is blocked by the canonical rewrite, defect, or security policy; review the plan evidence before creating an artifact.";
        var report = new PdfHealthReport(
            OfficeWorkflowOperation.RepairPlan,
            before,
            after: null,
            summary,
            canPersist,
            metrics);
        return new OperationArtifact(null, summary, report);
    }

    private static OperationArtifact Sanitize(
        ValidatedRequest request,
        List<OfficeDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        byte[] input = ReadInput(request.InputPath, request.Limits, cancellationToken);
        PdfHealthSnapshot before = CreateHealthSnapshot(input, request.PdfLoadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        // The PDF sanitize operation removes attachments and active content (scripts, unsafe actions and links, rich media),
        // through the shared hidden-data contract. The engine refuses to return output that still contains a selected item.
        PdfHiddenDataRemoval removal = PdfDocument.Load(input, request.PdfLoadOptions).RemoveHiddenDataCore(
            new OfficeHiddenDataOptions { Kinds = OfficeHiddenDataKinds.ActiveContent | OfficeHiddenDataKinds.Attachments },
            request.Limits.MaxOutputBytes,
            cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] output = removal.Result.ToBytes();
        PdfHealthSnapshot after = CreateHealthSnapshot(output, request.OutputPdfLoadOptions, cancellationToken);
        OfficeHiddenDataReport hiddenData = removal.Result.Report;
        int removed = removal.RemovedCount;
        int retained = hiddenData.Findings.Count(static finding => finding.Outcome == OfficeHiddenDataOutcome.Retained);
        var metrics = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["removedFindings"] = removed.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["retainedFindings"] = retained.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ["preserved"] = removal.Preservation.IsPreserved.ToString()
        };
        diagnostics.Add(WorkflowDiagnostics.Create(
            "SanitizationProof",
            $"Removed {removed:N0} item(s); post-save inventory found none of the selected items remaining.",
            stage: "sanitize",
            details: metrics));
        var report = new PdfHealthReport(
            OfficeWorkflowOperation.Sanitize,
            before,
            after,
            $"Sanitization removed {removed:N0} item(s) and verified the saved artifact.",
            removal.Preservation.IsPreserved,
            metrics);
        return new OperationArtifact(output, report.Summary, report);
    }

    private static PdfHealthSnapshot CreateHealthSnapshot(
        byte[] bytes,
        PdfLoadOptions loadOptions,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentPreflight preflight = PdfDocument.Preflight(bytes, loadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentInfo? info = preflight.DocumentInfo;
        PdfRepairReport? repairs = null;
        var diagnostics = new List<string>(preflight.Diagnostics);
        if (preflight.CanRead) {
            try {
                PdfAnalysisReport analysis = PdfDocument.Load(bytes, loadOptions)
                    .Analyze(PdfComplianceProfile.None, cancellationToken);
                info = analysis.Info;
                repairs = analysis.Repair;
                diagnostics.AddRange(repairs.Diagnostics.Select(static item => item.Message));
            } catch (Exception ex) when (ex is not OperationCanceledException and not OutOfMemoryException and not StackOverflowException) {
                diagnostics.Add("Analysis: " + ex.Message);
            }
        }

        PdfDocumentSecurityInfo security = info?.Security ?? preflight.Probe.Security;
        return new PdfHealthSnapshot(
            bytes.LongLength,
            info?.PageCount ?? 0,
            info?.EffectiveVersion ?? info?.HeaderVersion,
            preflight.CanRead,
            preflight.CanRewrite,
            security.HasEncryption,
            security.HasSignatures,
            info?.HasTaggedContent == true,
            info?.HasActiveContent == true,
            info?.HasEmbeddedFiles == true,
            repairs?.RepairCount ?? 0,
            repairs?.DetectionOnlyCount ?? 0,
            diagnostics);
    }

    internal static PdfLoadOptions CreatePdfLoadOptions(string? password, long maximumInputBytes) {
        return new PdfLoadOptions {
            Password = password,
            Limits = new PdfReadLimits { MaxInputBytes = maximumInputBytes }
        };
    }

    private static async Task ValidateStagedArtifactAsync(
        string stagingPath,
        string outputPath,
        ValidatedRequest request,
        CancellationToken cancellationToken) {
        PdfLoadOptions loadOptions = request.OutputPdfLoadOptions;
        string extension = Path.GetExtension(outputPath).ToLowerInvariant();
        switch (extension) {
            case ".mdb":
            case ".accdb":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                    ValidateAccessOutput(stream, extension, request.Limits.MaxOutputBytes, cancellationToken);
                break;
            case ".eml":
            case ".msg": {
                using FileStream stream = OpenStagedArtifact(stagingPath);
                var reader = new EmailDocumentReader(new EmailLoadOptions {
                    MaxInputBytes = request.Limits.MaxOutputBytes,
                    IncludeAttachmentContent = false
                });
                using EmailReadResult email = await reader.ReadDocumentAsync(stream, outputPath, cancellationToken)
                    .ConfigureAwait(false);
                EmailFileFormat expected = extension == ".eml" ? EmailFileFormat.Eml : EmailFileFormat.OutlookMsg;
                if (email.Document.Format != expected || email.HasErrors)
                    throw new InvalidDataException($"The generated {expected} email artifact could not be reopened.");
                break;
            }
            case ".cbz":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                    OfficeWorkflow.ValidateCbzArtifact(stream, request.Limits.MaxOutputBytes,
                        OfficeWorkflow.IsDiskBackedComicRoute(request.Route?.Id), cancellationToken);
                break;
            case ".azw3":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                    OfficeWorkflow.ValidateAzw3Artifact(stream, outputPath, request.Limits.MaxOutputBytes, cancellationToken);
                break;
            case ".epub" when request.Registration is null && OfficeWorkflow.IsPublicationEpubRoute(request.Route?.Id): {
                using FileStream stream = OpenStagedArtifact(stagingPath);
                var settings = request.UnifiedConversionOptions?.RouteOptions as OfficeWorkflowRouteOptions;
                var retentionLimits = request.Route!.Id is "pdf-epub" or "web-articles-epub" ? null : settings?.EpubManuscript?.RetentionLimits;
                await OfficeWorkflow.ValidateManuscriptArtifactAsync(stream, request.Limits.MaxOutputBytes,
                    retentionLimits, cancellationToken).ConfigureAwait(false);
                break;
            }
            case ".epub":
                using (FileStream stream = OpenStagedArtifact(stagingPath)) {
                    using var publication = OfficeIMO.Epub.EpubPublication.Load(stream, new OfficeIMO.Epub.EpubPublicationLoadOptions {
                        MaxInputBytes = request.Limits.MaxOutputBytes
                    }, cancellationToken);
                    _ = publication.Write(new OfficeIMO.Epub.EpubSaveOptions { MaxOutputBytes = request.Limits.MaxOutputBytes },
                        cancellationToken);
                }
                break;
            case ".pdf": {
                    PdfDocument document = await PdfDocument
                        .LoadAsync(stagingPath, loadOptions, cancellationToken)
                        .ConfigureAwait(false);
                    PdfDocumentInfo info = document.Inspect(loadOptions, cancellationToken);
                    if (info.PageCount == 0) throw new InvalidOperationException("Generated PDF has no pages.");
                    break;
                }
            case ".doc":
            case ".docx":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                using (WordDocument document = await WordDocument.LoadAsync(
                    stream,
                    cancellationToken: cancellationToken).ConfigureAwait(false)) { }
                break;
            case ".xml" when request.Route?.Id == "project-xml":
            case ".mpp" when request.Route?.Id == "project-xml-mpp":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                    await ValidateProjectOutputAsync(stream, request.Route.Id, request.UnifiedConversionOptions, request.Limits.MaxOutputBytes, cancellationToken).ConfigureAwait(false);
                break;
            case ".xlsx":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                using (ExcelDocument document = await ExcelDocument.LoadAsync(
                    stream,
                    cancellationToken: cancellationToken).ConfigureAwait(false)) { }
                break;
            case ".csv":
                using (FileStream stream = OpenStagedArtifact(stagingPath)) {
                    // Reading every record is the check; the output may have no records, as an empty worksheet has none.
                    OfficeIMO.Csv.CsvLoadOptions csvLoad = OfficeIMO.Csv.CsvProfiles.CreateLoadOptions(OfficeIMO.Csv.CsvProfile.Spreadsheet);
                    csvLoad.MaxInputBytes = request.Limits.MaxOutputBytes;
                    // The export writes commas; guessing would take a heading such as "Notes (a; b; c)" for more columns.
                    csvLoad.DetectDelimiter = false;
                    using OfficeIMO.Csv.CsvDocument document = await OfficeIMO.Csv.CsvDocument.LoadAsync(
                        stream, csvLoad, cancellationToken).ConfigureAwait(false);
                }
                break;
            case ".pptx":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                using (PowerPointDocument document = await PowerPointDocument.LoadAsync(
                    stream,
                    cancellationToken: cancellationToken).ConfigureAwait(false)) { }
                break;
            case ".ipynb":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                using (Jupyter.JupyterDocument document = await Jupyter.JupyterDocument.LoadAsync(stream,
                    new Jupyter.JupyterLoadOptions { MaxInputBytes = Math.Min(loadOptions.Limits.MaxInputBytes, int.MaxValue) },
                    cancellationToken).ConfigureAwait(false)) { }
                break;
            case ".odt":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                using (OfficeIMO.OpenDocument.OdtDocument document = await OfficeIMO.OpenDocument.OdtDocument.LoadAsync(
                    stream, cancellationToken: cancellationToken).ConfigureAwait(false)) { }
                break;
            case ".ods":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                using (OfficeIMO.OpenDocument.OdsDocument document = await OfficeIMO.OpenDocument.OdsDocument.LoadAsync(
                    stream, cancellationToken: cancellationToken).ConfigureAwait(false)) { }
                break;
            case ".odp":
                using (FileStream stream = OpenStagedArtifact(stagingPath))
                using (OfficeIMO.OpenDocument.OdpDocument document = await OfficeIMO.OpenDocument.OdpDocument.LoadAsync(
                    stream, cancellationToken: cancellationToken).ConfigureAwait(false)) { }
                break;
            case ".html":
                // The output byte limit bounds this artifact. Ingestion size budgets would reject valid large output.
                HtmlConversionLimits htmlLimits = HtmlConversionLimits.UntrustedDefaults;
                htmlLimits.MaxInputCharacters = (int)Math.Min(loadOptions.Limits.MaxInputBytes, int.MaxValue);
                htmlLimits.MaxHtmlNodes = null;
                _ = await HtmlConversionDocument.LoadAsync(
                    stagingPath,
                    new HtmlLoadOptions { Limits = htmlLimits, Encoding = Encoding.UTF8 },
                    cancellationToken).ConfigureAwait(false);
                break;
            case ".md":
                using (FileStream stream = OpenStagedArtifact(stagingPath)) {
                    using var reader = new StreamReader(stream, new UTF8Encoding(false, true));
                    // Only parseability is checked, so the syntax tree is not captured.
                    _ = MarkdownDocument.Parse(await reader.ReadToEndAsync(cancellationToken).ConfigureAwait(false),
                        new MarkdownLoadOptions { CaptureSyntaxTree = false });
                }
                break;
            default:
                throw new NotSupportedException("No output validator is registered for '" + extension + "'.");
        }
    }

    private static FileStream OpenStagedArtifact(string path) => new(
        path,
        FileMode.Open,
        FileAccess.Read,
        FileShare.Read,
        bufferSize: 81920,
        FileOptions.Asynchronous | FileOptions.SequentialScan);

    private static void EnsureVerifiedHealthArtifact(OfficeWorkflowOperation operation, PdfHealthReport? report) {
        if (operation is OfficeWorkflowOperation.Optimize or OfficeWorkflowOperation.Repair or OfficeWorkflowOperation.Sanitize or OfficeWorkflowOperation.ProtectPdf or OfficeWorkflowOperation.RemovePdfProtection or OfficeWorkflowOperation.SignPdf or OfficeWorkflowOperation.ConvertToPdfA or
                OfficeWorkflowOperation.AddPageNumbers or OfficeWorkflowOperation.AddWatermark or OfficeWorkflowOperation.CropPages &&
            report is not { Verified: true }) {
            throw new InvalidOperationException($"{operation} did not produce verified preservation evidence; no artifact will be published.");
        }
    }

    private static string AddSuffix(string path, int suffix) => OfficeFilePublisher.AddSuffix(path, suffix);

    private static void AddMessages(IEnumerable<string> warnings, bool hasLoss, List<OfficeDiagnostic> diagnostics) {
        foreach (string warning in warnings) {
            diagnostics.Add(WorkflowDiagnostics.Create(
                "ConversionWarning",
                warning,
                hasLoss ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information,
                "convert"));
        }
    }

    private static PdfOptimizationProfile ToOptimizationProfile(OfficeConversionProfile profile) => profile switch {
        OfficeConversionProfile.Faithful => PdfOptimizationProfile.Balanced,
        OfficeConversionProfile.Lightweight => PdfOptimizationProfile.MaximumCompression,
        OfficeConversionProfile.PrintReady => PdfOptimizationProfile.Archival,
        OfficeConversionProfile.TextOnly => throw new ArgumentException(
            "Lossless PDF optimization does not support the TextOnly output profile.", nameof(profile)),
        _ => throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unsupported output profile.")
    };

    private static byte[] EncodeUtf8Bounded(string value, long maximumOutputBytes) {
        int byteCount = Encoding.UTF8.GetByteCount(value);
        if (byteCount > maximumOutputBytes) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create(
                $"Generated artifact exceeded the configured {maximumOutputBytes:N0}-byte output limit while it was being encoded.");
        }
        return Encoding.UTF8.GetBytes(value);
    }



    private static OfficeWorkflowResult CreateResult(
        ValidatedRequest request,
        OfficeWorkflowStatus status,
        string? outputPath,
        long inputBytes,
        long outputBytes,
        TimeSpan duration,
        string summary,
        IReadOnlyList<OfficeDiagnostic> diagnostics,
        PdfHealthReport? report,
        PdfSignatureValidationReport? signatureReport = null,
        OfficeWorkflowConversionEvidence? conversionEvidence = null,
        string? outputSha256 = null) => new(
            request.Id,
            request.Operation,
            status,
            OfficeWorkflowFailureKind.None,
            outputPath,
            inputBytes,
            outputBytes,
            duration,
            summary,
            diagnostics,
            report, signatureReport: signatureReport, conversionEvidence: conversionEvidence, outputSha256: outputSha256);

    private static void Report(IProgress<OfficeWorkflowProgress>? progress, string id, string stage, string message, double fraction) {
        try {
            progress?.Report(new OfficeWorkflowProgress(id, stage, message, fraction));
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            // Progress observers cannot roll back publication, so observer failures must not change workflow truth.
        }
    }

    private static void EnforceInputLimit(string path, long size, OfficeOperationLimits limits) =>
        EnforceInputLimit(path, size, limits.MaxInputBytes);

    private static void EnforceInputLimit(string path, long size, long maximumBytes) {
        if (size > maximumBytes) {
            throw new OfficeLimitExceededException("workflow", nameof(OfficeOperationLimits.MaxInputBytes), maximumBytes, size,
                $"Input '{Path.GetFileName(path)}' is {size:N0} bytes, above the configured {maximumBytes:N0}-byte limit.");
        }
    }

    private static byte[] ReadInput(
        string path,
        OfficeOperationLimits limits,
        CancellationToken cancellationToken) =>
        OfficeWorkflowInputReader.ReadAllBytes(path, limits.MaxInputBytes, cancellationToken);

    private static void EnsurePdfExtension(string path) {
        if (!string.Equals(Path.GetExtension(path), ".pdf", StringComparison.OrdinalIgnoreCase)) {
            throw new ArgumentException("Document Health accepts PDF inputs.", nameof(path));
        }
    }

    private static string NormalizeExtension(string extension) => extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;

    private static string DescribeOperation(OfficeWorkflowOperation operation) => operation switch {
        OfficeWorkflowOperation.AnalyzeWordImages => "Analyzing embedded Word images",
        OfficeWorkflowOperation.OptimizeWordImages => "Optimizing embedded Word images in a separate copy",
        OfficeWorkflowOperation.ScanCleanup => "Preparing reviewed scan page appearances",
        OfficeWorkflowOperation.SignPdf => "Signing and verifying a separate PDF copy",
        OfficeWorkflowOperation.ProtectPdf => "Creating and verifying a protected PDF copy",
        OfficeWorkflowOperation.RemovePdfProtection => "Creating and verifying an unencrypted PDF copy",
        OfficeWorkflowOperation.ConvertToPdfA => "Converting a separate PDF/A copy",
        OfficeWorkflowOperation.AddPageNumbers => "Adding page numbers to a separate PDF copy",
        OfficeWorkflowOperation.AddWatermark => "Adding a watermark to a separate PDF copy",
        OfficeWorkflowOperation.CropPages => "Cropping the pages of a separate PDF copy",
        OfficeWorkflowOperation.ExtractPages => "Extracting the selected PDF pages",
        OfficeWorkflowOperation.Convert => "Converting with the first-party OfficeIMO format owner",
        OfficeWorkflowOperation.Inspect => "Inspecting PDF structure and capabilities",
        OfficeWorkflowOperation.Compare => "Comparing PDF structure and managed render output",
        OfficeWorkflowOperation.Optimize => "Applying deterministic lossless PDF optimization",
        OfficeWorkflowOperation.RepairPlan => "Planning a verified PDF repair artifact",
        OfficeWorkflowOperation.Repair => "Creating a verified PDF repair artifact",
        OfficeWorkflowOperation.Sanitize => "Removing forbidden PDF content and verifying the result",
        _ => "Running workflow"
    };

    private static void TryDelete(string path) {
        try {
            if (File.Exists(path)) File.Delete(path);
        } catch (IOException) {
            // Best-effort cleanup; the random staging name is never returned or published.
        } catch (UnauthorizedAccessException) {
            // Best-effort cleanup; the random staging name is never returned or published.
        }
    }

    private sealed record OperationArtifact(byte[]? Bytes, string Summary, PdfHealthReport? HealthReport,
        PdfSignatureValidationReport? SignatureReport = null, OfficeWorkflowConversionEvidence? ConversionEvidence = null,
        Stream? OutputStream = null);

    private sealed record PreparedRequest(
        string Id,
        OfficeWorkflowOperation Operation,
        ValidatedRequest? Validated,
        Exception? ValidationException);

    private sealed class InlineProgress<T>(Action<T> report) : IProgress<T> {
        public void Report(T value) => report(value);
    }

    private sealed record ValidatedRequest(
        string Id,
        OfficeWorkflowOperation Operation,
        string InputPath,
        string? ComparisonPath,
        string? OutputPath,
        OfficeWorkflowRoute? Route,
        OfficeFileConflictPolicy FileConflict,
        OfficeConversionProfile OutputProfile,
        OfficeOperationLimits Limits,
        PdfLoadOptions PdfLoadOptions,
        PdfLoadOptions ComparisonPdfLoadOptions,
        PdfLoadOptions OutputPdfLoadOptions,
        IOfficePublicationGuard? PublicationGuard = null,
        OfficeWorkflowStreamInput? InputStream = null,
        OfficeWorkflowStreamInput? ComparisonStream = null,
        OfficeWorkflowStreamOutput? OutputStream = null,
        PdfStandardEncryptionOptions? OutputEncryption = null,
        string? PdfOwnerPassword = null,
        IPdfExternalSigner? OutputSigner = null,
        PdfExternalSignatureOptions? OutputSignatureOptions = null,
        IPdfSignatureCryptographyProvider? OutputSignatureValidator = null,
        OfficeWorkflowRenderingOptions? ConversionOptions = null,
        OfficeScanCleanupOptions? ScanCleanup = null,
        OfficeWorkflowConversionRegistration? Registration = null,
        IOfficeConversionRouteOptions? RouteOptions = null,
        WordImageOptimizationOptions? WordImageOptimization = null,
        OfficeWorkflowDirectoryPackageInput? InputDirectoryPackage = null,
        OfficePageSelector? PageSelector = null,
        int MaxExtractedPages = 100_000,
        OfficePageSelector? ComparisonExpectedPages = null,
        OfficePageSelector? ComparisonActualPages = null,
        OfficeConversionOptions? UnifiedConversionOptions = null,
        PdfAExportOptions? PdfAConversion = null,
        PdfPageNumberOptions? PageNumbers = null,
        PdfTextWatermarkOptions? TextWatermark = null,
        PdfPageAttributeEdit? PageCrop = null);
}
