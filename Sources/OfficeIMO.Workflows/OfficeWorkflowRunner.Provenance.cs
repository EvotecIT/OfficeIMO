using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Provenance;
using static OfficeIMO.Workflows.OfficeProvenanceWorkflowAdapter;

namespace OfficeIMO.Workflows;

//Runs cross-format provenance workflows through the owning format packages.
public sealed partial class OfficeWorkflowRunner : IOfficeProvenanceWorkflowRunner {
    private readonly IOfficeProvenanceVerifier? _provenanceVerifier;
    private readonly IReadOnlyList<IOfficeProvenanceSignalDetector> _provenanceSignalDetectors;

    /// <summary>Creates a workflow runner without optional provenance providers.</summary>
    public OfficeWorkflowRunner() : this(null, null) { }

    /// <summary>Creates a workflow runner with optional cryptographic and provider-specific provenance services.</summary>
    public OfficeWorkflowRunner(
        IOfficeProvenanceVerifier? provenanceVerifier,
        IEnumerable<IOfficeProvenanceSignalDetector>? provenanceSignalDetectors = null)
        : this(provenanceVerifier, provenanceSignalDetectors, null) { }

    // Takes converters with their own settings, such as an iWork acceptance policy, in place of the default ones.
    internal OfficeWorkflowRunner(
        IOfficeProvenanceVerifier? provenanceVerifier,
        IEnumerable<IOfficeProvenanceSignalDetector>? provenanceSignalDetectors,
        IEnumerable<OfficeWorkflowConversionRegistration>? conversions)
        : this(provenanceVerifier, provenanceSignalDetectors, conversions, Execute, includeBuiltInOperations: true) { }

    private OfficeWorkflowRunner(
        IOfficeProvenanceVerifier? provenanceVerifier,
        IEnumerable<IOfficeProvenanceSignalDetector>? provenanceSignalDetectors,
        IEnumerable<OfficeWorkflowConversionRegistration>? conversions,
        Func<ValidatedRequest, List<OfficeDiagnostic>, CancellationToken, OperationArtifact> execute,
        bool includeBuiltInOperations) {
        (_conversions, ConversionRoutes) = SnapshotRegistrations(conversions ?? Array.Empty<OfficeWorkflowConversionRegistration>(), includeBuiltInOperations);
        _execute = execute;
        _registeredConversionsOnly = !includeBuiltInOperations;
        _provenanceVerifier = provenanceVerifier;
        _provenanceSignalDetectors = (provenanceSignalDetectors ?? Array.Empty<IOfficeProvenanceSignalDetector>())
            .Select(detector => detector ?? throw new ArgumentException(
                "Signal detector collections cannot contain null entries.", nameof(provenanceSignalDetectors)))
            .ToArray();
    }

    /// <summary>Runs one provenance request with bounded input and atomic removal publication.</summary>
    public async Task<OfficeProvenanceWorkflowResult> RunProvenanceAsync(
        OfficeProvenanceWorkflowRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        var stopwatch = Stopwatch.StartNew();
        var diagnostics = new List<OfficeDiagnostic>();
        ValidatedProvenanceRequest? validated = null;
        string? stagingPath = null;
        OfficeProvenanceFileSnapshot? inputSnapshot = null;
        long inputBytes = 0;
        string? inputSha256 = null;
        var checks = new OfficeProvenanceWorkflowChecks(OfficeProvenanceCheckStatus.NotRequested,
            OfficeProvenanceCheckStatus.NotRequested, OfficeProvenanceCheckStatus.NotRequested, OfficeProvenanceCheckStatus.NotRequested);
        WorkflowFailureStage failureStage = WorkflowFailureStage.Validation;

        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (_registeredConversionsOnly)
                throw new ArgumentException("This runner runs only its registered conversions; provenance operations are not available.", nameof(request));
            validated = ValidateProvenanceRequest(request);
            if (validated.Operation == OfficeProvenanceWorkflowOperation.Assess) checks = checks with {
                TextIntegrity = !validated.Assessment.InspectTextIntegrity ? OfficeProvenanceCheckStatus.Disabled : OfficeProvenanceCheckStatus.NotRequested,
                Verification = _provenanceVerifier == null ? OfficeProvenanceCheckStatus.NotConfigured : OfficeProvenanceCheckStatus.NotRequested,
                ProviderSignals = _provenanceSignalDetectors.Count == 0 ? OfficeProvenanceCheckStatus.NotConfigured : OfficeProvenanceCheckStatus.NotRequested
            };
            string ownerPackage = validated.Capability.OwnerPackage;
            Report(progress, validated.Id, "validate", "Validating provenance input and limits", 0.05D);
            cancellationToken.ThrowIfCancellationRequested();
            failureStage = WorkflowFailureStage.Input;
            if (request.AuditRootPhysicalPath != null &&
                (!OfficePathIdentity.IsSameOrDescendant(validated.InputPath, request.AuditRootPhysicalPath) ||
                 request.AuditRootIdentity != null &&
                 !string.Equals(OfficePathIdentity.GetPhysicalIdentityKey(request.AuditRootPhysicalPath),
                     request.AuditRootIdentity, StringComparison.Ordinal)))
                throw new InvalidDataException("The audited input moved outside its selected root.");
            inputBytes = new FileInfo(validated.InputPath).Length;
            long operationInputLimit = GetOperationInputLimit(validated);
            EnforceInputLimit(validated.InputPath, inputBytes, operationInputLimit);
            failureStage = WorkflowFailureStage.Snapshot;
            inputSnapshot = OfficeProvenanceFileSnapshot.Capture(
                validated.InputPath,
                operationInputLimit,
                cancellationToken,
                request.AuditRootPhysicalPath,
                request.AuditRootIdentity);
            inputSnapshot.SealForProviderAccess();
            string operationInputPath = inputSnapshot.FilePath;
            inputBytes = inputSnapshot.Length;
            inputSha256 = inputSnapshot.Sha256Hex;
            if (validated.ExpectedInputSha256 is not null && !string.Equals(inputSha256, validated.ExpectedInputSha256, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("The input changed after review. Assess it again before creating a copy.");
            diagnostics.Add(WorkflowDiagnostics.Create(
                validated.Operation switch {
                    OfficeProvenanceWorkflowOperation.Inspect => "InspectionSnapshot",
                    OfficeProvenanceWorkflowOperation.Assess => "AssessmentSnapshot",
                    _ => "RemovalSnapshot"
                },
                validated.Operation switch {
                    OfficeProvenanceWorkflowOperation.Inspect =>
                        "Structural provenance was inspected from one bounded immutable input snapshot.",
                    OfficeProvenanceWorkflowOperation.Assess =>
                        "Structural, text-integrity, verification, and provider evidence were collected from one bounded immutable input snapshot.",
                    _ => "Removal preflight and mutation used one bounded immutable input snapshot."
                },
                stage: "validate"));

            Report(progress, validated.Id, "inspect", "Inspecting through " + ownerPackage, 0.2D);
            failureStage = WorkflowFailureStage.Operation;
            OfficeProvenanceOptions inspectionOptions = validated.Operation switch {
                OfficeProvenanceWorkflowOperation.Assess => validated.Assessment.Structural,
                OfficeProvenanceWorkflowOperation.Remove => validated.RemovalInputInspection,
                _ => validated.Inspection
            };
            checks = checks with { Structural = OfficeProvenanceCheckStatus.Failed };
            OfficeProvenanceReport structural = await Task.Run(
                () => OfficeProvenanceWorkflowAdapter.Inspect(
                    validated.Owner,
                    operationInputPath,
                    inspectionOptions,
                    validated.InputPath,
                    cancellationToken),
                cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            if (structural.Format == OfficeProvenanceAssetFormat.Unknown) {
                throw new NotSupportedException("The input is not a supported provenance asset.");
            }
            if (!validated.Format.AssetFormats.Contains(structural.Format)) {
                throw new InvalidDataException(
                    $"The input contents identify as {structural.Format}, which does not match the registered {validated.Format.Extension} format.");
            }

            checks = checks with { Structural = OfficeProvenanceCheckStatus.Completed };

            if (validated.Operation == OfficeProvenanceWorkflowOperation.Inspect) {
                inputSnapshot.VerifyPrimaryFile(cancellationToken);
                inputSnapshot.Dispose();
                inputSnapshot = null;
                Report(progress, validated.Id, "complete", "Structural provenance report is ready", 1D);
                return CreateProvenanceResult(
                    validated, OfficeWorkflowStatus.Completed, OfficeWorkflowFailureKind.None,
                    ownerPackage, null, inputBytes, 0, stopwatch.Elapsed,
                    DescribeInspection(structural), diagnostics, inspection: structural, inputSha256: inputSha256);
            }

            if (validated.Operation == OfficeProvenanceWorkflowOperation.Assess) {
                Report(progress, validated.Id, "assess", "Collecting optional verification and signal evidence", 0.55D);
                checks = checks with { TextIntegrity = !validated.Assessment.InspectTextIntegrity ? OfficeProvenanceCheckStatus.Disabled :
                    IsTextLike(structural.Format) ? OfficeProvenanceCheckStatus.NotRequested : OfficeProvenanceCheckStatus.Unsupported };
                // Encoding resolution is part of the text check and may itself fail.
                if (validated.Assessment.InspectTextIntegrity && IsTextLike(structural.Format))
                    checks = checks with { TextIntegrity = OfficeProvenanceCheckStatus.Failed };
                Encoding? textEncoding = validated.Assessment.InspectTextIntegrity && IsTextLike(structural.Format)
                    ? OfficeProvenanceWorkflowAdapter.ResolveTextEncoding(
                        validated.Owner,
                        structural.Format,
                        operationInputPath,
                        validated.Assessment.TextIntegrity.MaxEncodedBytes,
                        cancellationToken)
                    : null;
                // Successful encoding preflight does not mean the Unicode scan has started.
                if (validated.Assessment.InspectTextIntegrity && IsTextLike(structural.Format))
                    checks = checks with { TextIntegrity = OfficeProvenanceCheckStatus.NotRequested };
                bool readsReferencedFiles = _provenanceVerifier is not (null or IOfficeSelfContainedProvenanceVerifier) || _provenanceSignalDetectors.Count != 0;
                if (readsReferencedFiles) {
                    inputSnapshot!.CaptureExternalManifestDependencies(
                        validated.InputPath,
                        structural,
                        validated.Assessment.Structural.MaxManifestBytes,
                        validated.Assessment.Structural.MaxExpandedContainerBytes,
                        cancellationToken);
                }
                OfficeProvenanceAssessmentReport assessment = await Task.Run(
                    () => OfficeProvenanceAssessment.AssessSnapshotFile(
                        operationInputPath,
                        validated.InputPath,
                        structural,
                        validated.Assessment,
                        _provenanceVerifier,
                        _provenanceSignalDetectors,
                        cancellationToken,
                        textEncoding, (check, state) => checks = check switch {
                            OfficeProvenanceAssessment.Check.TextIntegrity => checks with { TextIntegrity = state },
                            OfficeProvenanceAssessment.Check.Verification => checks with { Verification = state },
                            _ => checks with { ProviderSignals = state }
                        }, validated.Owner == ProvenanceOwner.Word
                            ? () => OfficeProvenanceWorkflowAdapter.InspectDocumentText(validated.Owner,
                                operationInputPath, validated.Assessment, structural.ExpandedInspectionBytes, cancellationToken)
                            : null),
                    cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                inputSnapshot!.VerifyPrimaryFile(cancellationToken);
                if (readsReferencedFiles) inputSnapshot!.VerifyExternalManifestDependencies(cancellationToken);
                inputSnapshot!.Dispose();
                inputSnapshot = null;
                Report(progress, validated.Id, "complete", "Provenance assessment is ready", 1D);
                return CreateProvenanceResult(
                    validated, OfficeWorkflowStatus.Completed, OfficeWorkflowFailureKind.None,
                    ownerPackage, null, inputBytes, 0, stopwatch.Elapsed,
                    DescribeAssessment(assessment), diagnostics, assessment: assessment, inputSha256: inputSha256);
            }

            if (validated.Owner == ProvenanceOwner.Core && !SupportsCoreRemoval(structural.Format)) {
                throw new NotSupportedException(
                    "Inspection is supported, but no safe mutation owner is registered for this asset format.");
            }

            long remainingExpandedBytes = validated.RemovalInputInspection.MaxExpandedContainerBytes;
            ConsumeExpandedProcessingBytes(ref remainingExpandedBytes, structural.ExpandedInspectionBytes);

            failureStage = WorkflowFailureStage.Output;
            string outputDirectory = Path.GetDirectoryName(validated.OutputPath!)!;
            Directory.CreateDirectory(outputDirectory);
            stagingPath = Path.Combine(
                outputDirectory,
                "." + Path.GetFileNameWithoutExtension(validated.OutputPath) + "." +
                Guid.NewGuid().ToString("N") + Path.GetExtension(validated.OutputPath));
            Report(progress, validated.Id, "remove", "Removing selected carriers through " + ownerPackage, 0.48D);
            failureStage = WorkflowFailureStage.Operation;
            OfficeProvenanceRemovalResult removal;
            try {
                OfficeProvenanceRemovalOptions removalOptions = CloneRemovalOptions(
                    validated.Removal,
                    validated.Removal.Limits.MaxAssetBytes,
                    validated.Removal.EffectiveMaxOutputBytes);
                removalOptions.Limits.MaxExpandedContainerBytes = Math.Max(1L, remainingExpandedBytes);
                removal = await Task.Run(
                    () => OfficeProvenanceWorkflowAdapter.Remove(
                        validated.Owner, operationInputPath, stagingPath, removalOptions, cancellationToken),
                    cancellationToken).ConfigureAwait(false);
            } catch (Exception exception) when (exception is IOException and not OfficeLimitExceededException or UnauthorizedAccessException) {
                failureStage = WorkflowFailureStage.Output;
                throw;
            }
            cancellationToken.ThrowIfCancellationRequested();
            ConsumeExpandedProcessingBytes(ref remainingExpandedBytes, removal.ExpandedInspectionBytes);
            inputSnapshot!.VerifyPrimaryFile(cancellationToken);

            failureStage = WorkflowFailureStage.Output;
            long stagedBytes = new FileInfo(stagingPath).Length;
            if (stagedBytes > validated.Limits.MaxOutputBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", validated.Limits.MaxOutputBytes, message: $"Generated artifact is {stagedBytes:N0} bytes, above the configured {validated.Limits.MaxOutputBytes:N0}-byte limit.");
            }

            Report(progress, validated.Id, "validate-output", "Reopening the staged artifact through " + ownerPackage, 0.72D);
            using StagedArtifactFingerprint stagedFingerprint = StagedArtifactFingerprint.CaptureExpected(
                stagingPath,
                validated.Limits.MaxOutputBytes,
                removal.DataLength,
                removal.ComputeDataSha256(cancellationToken),
                cancellationToken);
            OfficeProvenanceOptions outputInspectionOptions = CloneInspectionOptions(
                validated.RemovalOutputInspection,
                validated.RemovalOutputInspection.MaxAssetBytes);
            outputInspectionOptions.MaxExpandedContainerBytes = Math.Max(1L, remainingExpandedBytes);
            OfficeProvenanceReport reopened = await Task.Run(
                () => OfficeProvenanceWorkflowAdapter.Inspect(
                    validated.Owner,
                    stagingPath,
                    outputInspectionOptions,
                    validated.OutputPath,
                    cancellationToken),
                cancellationToken).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            ConsumeExpandedProcessingBytes(ref remainingExpandedBytes, reopened.ExpandedInspectionBytes);
            EnsureEquivalent(removal.After, reopened);
            stagedFingerprint.VerifyStagingPath(
                stagingPath,
                validated.Limits.MaxOutputBytes,
                cancellationToken);
            diagnostics.Add(WorkflowDiagnostics.Create(
                "ProvenanceOutputReopened",
                "The staged artifact was reopened through its owning format API and matched the in-memory removal report.",
                stage: "validate-output",
                details: new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["ownerPackage"] = ownerPackage,
                    ["remainingCarriers"] = reopened.Evidence.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["stagedBytes"] = stagedBytes.ToString(System.Globalization.CultureInfo.InvariantCulture)
            }));
            cancellationToken.ThrowIfCancellationRequested();

            failureStage = WorkflowFailureStage.Output;
            string ownedStagingPath = stagingPath;
            stagingPath = null;
            string publishedPath = await PublishVerifiedAsync(
                ownedStagingPath,
                validated.OutputPath!,
                validated.FileConflict,
                validated.BatchBlockedOutputIdentities,
                validated.BatchOwnReservedOutputIdentity,
                stagedFingerprint,
                validated.PublicationGuard,
                validated.FileConflict == OfficeFileConflictPolicy.Replace &&
                OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(validated.InputPath, validated.OutputPath!)
                    ? inputSnapshot
                    : null,
                validated.Limits.MaxOutputBytes,
                cancellationToken,
                beforePublish: () => Report(
                    progress,
                    validated.Id,
                    "publish",
                    "Publishing the verified provenance artifact",
                    0.9D),
                beforeCommitFinalized: path => {
                    Report(progress, validated.Id, "finalize", "Finalizing the verified provenance artifact", 0.98D);
                    stagedFingerprint.VerifyPublishedPath(path, validated.Limits.MaxOutputBytes, cancellationToken);
                },
                backupCleanupFailed: (path, exception) => {
                    diagnostics.Add(WorkflowDiagnostics.Create(
                        "ProvenanceBackupCleanupFailed",
                        "The cleaned artifact was published, but the displaced original could not be deleted and remains available for operator cleanup.",
                        OfficeDiagnosticSeverity.Warning,
                        "cleanup",
                        new Dictionary<string, string>(StringComparer.Ordinal) {
                            ["retainedPath"] = path,
                            ["exceptionType"] = exception.GetType().Name
                        }));
                }).ConfigureAwait(false);
            TryDisposeSnapshot(ref inputSnapshot, diagnostics);
            long outputBytes = stagedFingerprint.Length;
            diagnostics.Add(WorkflowDiagnostics.Create(
                "AtomicPublication",
                "The verified artifact was staged in the destination directory, identity-pinned, and atomically published.",
                stage: "publish"));
            Report(progress, validated.Id, "complete", "Provenance removal completed", 1D);
            return CreateProvenanceResult(
                validated, OfficeWorkflowStatus.Completed, OfficeWorkflowFailureKind.None,
                ownerPackage, publishedPath, inputBytes, outputBytes, stopwatch.Elapsed,
                DescribeRemoval(removal, reopened), diagnostics,
                before: removal.Before,
                after: reopened,
                changes: removal.Changes,
                wasReserialized: removal.WasReserialized,
                wereInvalidatedSignaturesRemoved: removal.WereInvalidatedSignaturesRemoved,
                inputSha256: inputSha256, outputSha256: stagedFingerprint.Sha256Hex);
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            TryDisposeSnapshot(ref inputSnapshot, diagnostics);
            bool stagingCleaned = TryCleanupStaging(ref stagingPath, diagnostics);
            diagnostics.Add(WorkflowDiagnostics.Create(
                "Cancelled",
                stagingCleaned
                    ? "The provenance workflow was cancelled before publication; no staged artifact was retained."
                    : "The provenance workflow was cancelled before publication, but staging cleanup failed; the retained path is reported in diagnostics.",
                OfficeDiagnosticSeverity.Information,
                "cancel"));
            return new OfficeProvenanceWorkflowResult(
                validated?.Id ?? request.Id,
                validated?.Operation ?? request.Operation,
                OfficeWorkflowStatus.Canceled,
                OfficeWorkflowFailureKind.None,
                GetResultPackage(validated, request),
                null,
                inputBytes,
                0,
                stopwatch.Elapsed,
                "Cancelled",
                diagnostics, inputPath: validated?.InputPath ?? request.InputPath, inputSha256: inputSha256, checks: checks);
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            TryDisposeSnapshot(ref inputSnapshot, diagnostics);
            TryCleanupStaging(ref stagingPath, diagnostics);
            diagnostics.Add(WorkflowDiagnostics.Create(
                "ProvenanceWorkflowFailed",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                GetDiagnosticStage(failureStage),
                new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["exceptionType"] = exception.GetType().Name
                }));
            return new OfficeProvenanceWorkflowResult(
                validated?.Id ?? request.Id,
                validated?.Operation ?? request.Operation,
                OfficeWorkflowStatus.Failed,
                ClassifyFailure(exception, failureStage),
                GetResultPackage(validated, request),
                null,
                inputBytes,
                0,
                stopwatch.Elapsed,
                "Provenance workflow failed: " + exception.Message,
                diagnostics, inputPath: validated?.InputPath ?? request.InputPath, inputSha256: inputSha256, checks: checks);
        } finally {
            try {
                inputSnapshot?.Dispose();
            } catch (Exception) when (inputSnapshot is not null) {
                // Catch paths already record cleanup failures. Never let one skip staged-output cleanup.
            } finally {
                if (stagingPath is not null) TryDelete(stagingPath);
            }
        }
    }

    private static string GetResultPackage(
        ValidatedProvenanceRequest? validated,
        OfficeProvenanceWorkflowRequest request) {
        if (validated is not null) return validated.Capability.OwnerPackage;
        try {
            return OfficeProvenanceWorkflowCatalog.FindByPath(request.InputPath)?.OwnerPackage ?? "OfficeIMO.Core";
        } catch (Exception exception) when (exception is ArgumentException or NotSupportedException) {
            return "OfficeIMO.Core";
        }
    }

    private static void TryDisposeSnapshot(
        ref OfficeProvenanceFileSnapshot? snapshot,
        ICollection<OfficeDiagnostic> diagnostics) {
        if (snapshot is null) return;
        try {
            snapshot.Dispose();
            snapshot = null;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            diagnostics.Add(WorkflowDiagnostics.Create(
                "ProvenanceSnapshotCleanupFailed",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                "cleanup",
                new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["exceptionType"] = exception.GetType().Name
                }));
        }
    }

    private static bool TryCleanupStaging(
        ref string? stagingPath,
        ICollection<OfficeDiagnostic> diagnostics) {
        if (stagingPath is null) return true;
        string retainedPath = stagingPath;
        try {
            File.Delete(retainedPath);
            stagingPath = null;
            return true;
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            stagingPath = null;
            diagnostics.Add(WorkflowDiagnostics.Create(
                "ProvenanceStagingCleanupFailed",
                $"The staged provenance artifact could not be removed; '{retainedPath}' is retained for operator cleanup.",
                OfficeDiagnosticSeverity.Error,
                "cleanup",
                new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["retainedPath"] = retainedPath,
                    ["exceptionType"] = exception.GetType().Name
                }));
            return false;
        }
    }

    private static ValidatedProvenanceRequest ValidateProvenanceRequest(OfficeProvenanceWorkflowRequest request) {
        if ((request.Id == null || string.IsNullOrWhiteSpace(request.Id))) throw new ArgumentException("Request id cannot be empty.", nameof(request));
        if (!Enum.IsDefined(typeof(OfficeProvenanceWorkflowOperation), request.Operation)) {
            throw new ArgumentOutOfRangeException(nameof(request), request.Operation, "Choose a supported provenance operation.");
        }
        if (!Enum.IsDefined(typeof(OfficeFileConflictPolicy), request.FileConflict)) {
            throw new ArgumentOutOfRangeException(nameof(request), request.FileConflict, "Choose a supported output conflict policy.");
        }
        if ((request.InputPath == null || string.IsNullOrWhiteSpace(request.InputPath))) throw new ArgumentException("Input path cannot be empty.", nameof(request));
        string inputPath = Path.GetFullPath(request.InputPath);
        if (!File.Exists(inputPath)) throw new FileNotFoundException("The provenance input file does not exist.", inputPath);
        OfficeProvenanceWorkflowCapability capability = OfficeProvenanceWorkflowCatalog.FindByPath(inputPath) ??
            throw new NotSupportedException(
                "The provenance workflow accepts only formats registered to an OfficeIMO owner. Use the owning low-level API when inspecting unregistered content.");
        OfficeProvenanceWorkflowFormat format = OfficeProvenanceWorkflowCatalog.FindFormatByPath(inputPath)!;
        if (!capability.Supports(request.Operation)) {
            throw new NotSupportedException(
                $"The OfficeIMO owner for {format.Extension} does not support the requested {request.Operation} provenance operation.");
        }
        OfficeOperationLimits limits = (request.Limits ?? throw new ArgumentException("Workflow limits cannot be null.", nameof(request))).CloneAndValidate();
        OfficeProvenanceOptions inspection = CloneInspectionOptions(
            request.Inspection ?? throw new ArgumentException("Inspection options cannot be null.", nameof(request)),
            limits);
        OfficeProvenanceAssessmentOptions assessment = CloneAssessmentOptions(
            request.Assessment ?? throw new ArgumentException("Assessment options cannot be null.", nameof(request)),
            limits);
        OfficeProvenanceRemovalOptions removalSource = request.Removal ??
            throw new ArgumentException("Removal options cannot be null.", nameof(request));
        OfficeProvenanceRemovalOptions removal = CloneRemovalOptions(
            removalSource,
            limits.MaxInputBytes,
            limits.MaxOutputBytes);
        OfficeProvenanceOptions removalInputInspection = CreateInspectionOptions(
            removalSource,
            limits.MaxInputBytes);
        OfficeProvenanceOptions removalOutputInspection = CreateOutputInspectionOptions(removal);
        string? outputPath = (request.OutputPath == null || string.IsNullOrWhiteSpace(request.OutputPath)) ? null : Path.GetFullPath(request.OutputPath);

        if (request.Operation == OfficeProvenanceWorkflowOperation.Remove) {
            outputPath ??= Path.Combine(
                Path.GetDirectoryName(inputPath)!,
                Path.GetFileNameWithoutExtension(inputPath) + ".provenance-cleaned" + Path.GetExtension(inputPath));
            if (!string.Equals(Path.GetExtension(inputPath), Path.GetExtension(outputPath), StringComparison.OrdinalIgnoreCase)) {
                throw new ArgumentException("Provenance removal preserves the input format and requires the same output extension.", nameof(request));
            }
        } else if (outputPath is not null) {
            throw new ArgumentException("Inspect and assess are report-only operations and do not publish an artifact.", nameof(request));
        }

        if (request.ExpectedInputSha256 is not null && (request.ExpectedInputSha256.Length != 64 ||
            request.ExpectedInputSha256.Any(character => !Uri.IsHexDigit(character))))
            throw new ArgumentException("ExpectedInputSha256 must be a 64-character hexadecimal SHA-256 digest.");
        return new ValidatedProvenanceRequest(
            request.ExpectedInputSha256,
            request.PublicationGuard,
            request.Id,
            request.Operation,
            inputPath,
            outputPath,
            capability.Owner,
            capability,
            format,
            request.FileConflict,
            request.BatchBlockedOutputIdentities,
            request.BatchOwnReservedOutputIdentity,
            limits,
            inspection,
            assessment,
            removal,
            removalInputInspection,
            removalOutputInspection);
    }

    private static OfficeProvenanceOptions CloneInspectionOptions(OfficeProvenanceOptions source, OfficeOperationLimits limits) => new() {
        MaxAssetBytes = Math.Min(source.MaxAssetBytes, limits.MaxInputBytes),
        MaxManifestBytes = Math.Min(source.MaxManifestBytes, Math.Min(source.MaxAssetBytes, limits.MaxInputBytes)),
        MaxCarriers = source.MaxCarriers,
        MaxContainerEntries = source.MaxContainerEntries,
        MaxExpandedContainerBytes = source.MaxExpandedContainerBytes,
        ProcessEmbeddedAssets = source.ProcessEmbeddedAssets,
        MaxEmbeddedAssets = source.MaxEmbeddedAssets
    };

    private static OfficeProvenanceAssessmentOptions CloneAssessmentOptions(
        OfficeProvenanceAssessmentOptions source,
        OfficeOperationLimits limits) {
        var clone = new OfficeProvenanceAssessmentOptions {
            InspectTextIntegrity = source.InspectTextIntegrity
        };
        CopyInspectionOptions(source.Structural, clone.Structural, limits.MaxInputBytes);
        clone.TextIntegrity.MaxEncodedBytes = Math.Min(source.TextIntegrity.MaxEncodedBytes, limits.MaxInputBytes);
        clone.TextIntegrity.MaxCharacters = source.TextIntegrity.MaxCharacters;
        clone.TextIntegrity.MaxFindings = source.TextIntegrity.MaxFindings;
        clone.TextIntegrity.IgnoreLeadingByteOrderMark = source.TextIntegrity.IgnoreLeadingByteOrderMark;
        clone.TextIntegrity.IncludeTypographicSpaces = source.TextIntegrity.IncludeTypographicSpaces;
        clone.TextIntegrity.IncludeVariationSelectors = source.TextIntegrity.IncludeVariationSelectors;
        clone.Verification.Timeout = source.Verification.Timeout;
        clone.Verification.MaxReportBytes = source.Verification.MaxReportBytes;
        clone.Verification.AllowNetworkAccess = source.Verification.AllowNetworkAccess;
        clone.Verification.IncludeRawReport = source.Verification.IncludeRawReport;
        clone.Verification.TrustAnchorsPath = source.Verification.TrustAnchorsPath;
        clone.Verification.AllowedListPath = source.Verification.AllowedListPath;
        clone.Verification.TrustConfigurationPath = source.Verification.TrustConfigurationPath;
        return clone;
    }

    private static OfficeProvenanceRemovalOptions CloneRemovalOptions(
        OfficeProvenanceRemovalOptions source,
        long maximumInputBytes,
        long maximumOutputBytes) {
        var clone = new OfficeProvenanceRemovalOptions {
            RemoveC2paManifests = source.RemoveC2paManifests,
            RemoveExternalC2paReferences = source.RemoveExternalC2paReferences,
            RemoveAiSourceMetadata = source.RemoveAiSourceMetadata,
            RequireStructurallyValidCarrier = source.RequireStructurallyValidCarrier,
            SignatureMutationPolicy = source.SignatureMutationPolicy,
            ProcessEmbeddedAssets = source.ProcessEmbeddedAssets,
            MaxEmbeddedAssets = source.MaxEmbeddedAssets,
            MaxOutputBytes = Math.Min(source.EffectiveMaxOutputBytes, maximumOutputBytes)
        };
        CopyInspectionOptions(source.Limits, clone.Limits, maximumInputBytes);
        return clone;
    }

    private static OfficeProvenanceOptions CreateInspectionOptions(
        OfficeProvenanceRemovalOptions removal,
        long maximumAssetBytes) {
        var options = new OfficeProvenanceOptions();
        CopyInspectionOptions(removal.Limits, options, maximumAssetBytes);
        options.ProcessEmbeddedAssets = removal.ProcessEmbeddedAssets && removal.Limits.ProcessEmbeddedAssets;
        options.MaxEmbeddedAssets = Math.Min(removal.MaxEmbeddedAssets, removal.Limits.MaxEmbeddedAssets);
        return options;
    }

    private static long GetOperationInputLimit(ValidatedProvenanceRequest request) => request.Operation switch {
        OfficeProvenanceWorkflowOperation.Inspect => request.Inspection.MaxAssetBytes,
        OfficeProvenanceWorkflowOperation.Assess => request.Assessment.Structural.MaxAssetBytes,
        OfficeProvenanceWorkflowOperation.Remove => request.RemovalInputInspection.MaxAssetBytes,
        _ => request.Limits.MaxInputBytes
    };

    private static OfficeProvenanceOptions CloneInspectionOptions(
        OfficeProvenanceOptions source,
        long maximumAssetBytes) {
        var clone = new OfficeProvenanceOptions();
        CopyInspectionOptions(source, clone, maximumAssetBytes);
        return clone;
    }

    internal static void ConsumeExpandedProcessingBytes(ref long remainingBytes, long consumedBytes) {
        if (consumedBytes < 0 || consumedBytes > remainingBytes) {
            throw OfficeProvenanceLimitException.Create("MaxExpandedContainerBytes", null,
                "The provenance workflow exceeds the configured cumulative expanded-data limit.");
        }
        remainingBytes -= consumedBytes;
    }

    private static OfficeProvenanceOptions CreateOutputInspectionOptions(
        OfficeProvenanceRemovalOptions removal) {
        OfficeProvenanceOptions options = CreateInspectionOptions(
            removal,
            removal.EffectiveMaxOutputBytes);
        options.MaxAssetBytes = removal.EffectiveMaxOutputBytes;
        options.MaxManifestBytes = Math.Min(removal.Limits.MaxManifestBytes, options.MaxAssetBytes);
        return options;
    }

    private static void CopyInspectionOptions(
        OfficeProvenanceOptions source,
        OfficeProvenanceOptions destination,
        long maximumAssetBytes) {
        destination.MaxAssetBytes = Math.Min(source.MaxAssetBytes, maximumAssetBytes);
        destination.MaxManifestBytes = Math.Min(source.MaxManifestBytes, destination.MaxAssetBytes);
        destination.MaxCarriers = source.MaxCarriers;
        destination.MaxContainerEntries = source.MaxContainerEntries;
        destination.MaxExpandedContainerBytes = source.MaxExpandedContainerBytes;
        destination.ProcessEmbeddedAssets = source.ProcessEmbeddedAssets;
        destination.MaxEmbeddedAssets = source.MaxEmbeddedAssets;
    }

    internal static void EnsureEquivalent(OfficeProvenanceReport expected, OfficeProvenanceReport actual) {
        bool evidenceMatches = expected.Evidence.Count == actual.Evidence.Count &&
            expected.Evidence.Zip(actual.Evidence, (first, second) => (First: first, Second: second)).All(pair =>
                pair.First.Carrier == pair.Second.Carrier &&
                string.Equals(pair.First.Location, pair.Second.Location, StringComparison.Ordinal) &&
                pair.First.IsStructurallyValid == pair.Second.IsStructurallyValid &&
                pair.First.PayloadLength == pair.Second.PayloadLength &&
                string.Equals(pair.First.Value, pair.Second.Value, StringComparison.Ordinal) &&
                pair.First.DigitalSourceKind == pair.Second.DigitalSourceKind);
        if (expected.Format != actual.Format || !evidenceMatches) {
            throw new InvalidDataException("The reopened artifact did not match the provenance removal report.");
        }
    }

    private static string DescribeInspection(OfficeProvenanceReport report) =>
        $"Inspected {report.Format}; found {report.Evidence.Count:N0} structural provenance carrier(s).";

    private static string DescribeAssessment(OfficeProvenanceAssessmentReport report) =>
        $"Assessed {report.Structural.Format}; structural carriers: {report.Structural.Evidence.Count:N0}; " +
        $"text integrity: {report.TextIntegrityStatus}" +
        (report.TextIntegrity == null ? "; " : $" ({report.TextIntegrity.Findings.Count:N0} finding(s)); ") +
        $"verification: {report.VerificationStatus}; provider signals: {report.ProviderSignalsStatus}.";

    private static string DescribeRemoval(OfficeProvenanceRemovalResult result, OfficeProvenanceReport reopened) =>
        $"Applied {result.Changes.Count:N0} provenance change(s); {reopened.Evidence.Count:N0} carrier(s) remain after verified publication.";

    private static OfficeProvenanceWorkflowResult CreateProvenanceResult(
        ValidatedProvenanceRequest request,
        OfficeWorkflowStatus status,
        OfficeWorkflowFailureKind failureKind,
        string ownerPackage,
        string? outputPath,
        long inputBytes,
        long outputBytes,
        TimeSpan duration,
        string summary,
        IReadOnlyList<OfficeDiagnostic> diagnostics,
        OfficeProvenanceReport? inspection = null,
        OfficeProvenanceAssessmentReport? assessment = null,
        OfficeProvenanceReport? before = null,
        OfficeProvenanceReport? after = null,
        IReadOnlyList<OfficeProvenanceChange>? changes = null,
        bool wasReserialized = false,
        bool wereInvalidatedSignaturesRemoved = false,
        string? inputSha256 = null, string? outputSha256 = null) => new(
            request.Id,
            request.Operation,
            status,
            failureKind,
            ownerPackage,
            outputPath,
            inputBytes,
            outputBytes,
            duration,
            summary,
            diagnostics,
            inspection,
            assessment,
            before,
            after,
            changes,
            wasReserialized,
            wereInvalidatedSignaturesRemoved, request.InputPath, inputSha256, outputSha256);

    private sealed record ValidatedProvenanceRequest(
        string? ExpectedInputSha256,
        IOfficePublicationGuard? PublicationGuard,
        string Id,
        OfficeProvenanceWorkflowOperation Operation,
        string InputPath,
        string? OutputPath,
        ProvenanceOwner Owner,
        OfficeProvenanceWorkflowCapability Capability,
        OfficeProvenanceWorkflowFormat Format,
        OfficeFileConflictPolicy FileConflict,
        SortedSet<string>? BatchBlockedOutputIdentities,
        string? BatchOwnReservedOutputIdentity,
        OfficeOperationLimits Limits,
        OfficeProvenanceOptions Inspection,
        OfficeProvenanceAssessmentOptions Assessment,
        OfficeProvenanceRemovalOptions Removal,
        OfficeProvenanceOptions RemovalInputInspection,
        OfficeProvenanceOptions RemovalOutputInspection);
}
