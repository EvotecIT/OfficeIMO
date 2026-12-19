using OfficeIMO.Internal;
using System.Text.Json;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    /// <inheritdoc />
    public async Task<PdfRedactionBatchResult> RunRedactionBatchAsync(
        PdfRedactionBatchRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        BuiltRedactionBatch built = await BuildBatchItemsAsync(request, cancellationToken).ConfigureAwait(false);
        PdfRedactionWorkflowRequest[] items = built.Items;
        string manifestPath = Path.GetFullPath(request.ManifestPath);
        string physicalManifestPath = built.PhysicalManifestPath;
        PdfRedactionBatchResult result;
        if (request.PublicationPolicy == PdfRedactionBatchPublicationPolicy.AtomicAll) {
            return await RunAtomicRedactionBatchAsync(items, physicalManifestPath, request.Limits.MaxEvidenceBytes, request.FileConflict, progress, cancellationToken).ConfigureAwait(false);
        } else {
            result = await RunContinuePerItemBatchAsync(items, progress, cancellationToken).ConfigureAwait(false);
        }

        byte[] manifest = JsonSerializer.SerializeToUtf8Bytes(new PdfRedactionBatchRecord(result), PdfRedactionWorkflowJsonContext.Default.PdfRedactionBatchRecord);
        if (manifest.LongLength > request.Limits.MaxEvidenceBytes) throw new OfficeLimitExceededException("workflow", "MaxEvidenceBytes", request.Limits.MaxEvidenceBytes, message: "Privacy-safe redaction batch manifest exceeds the configured evidence-byte limit.");
        try {
            PublishPreparedFiles(new[] { new PreparedFile(manifestPath, manifest, physicalManifestPath) }, request.FileConflict, cancellationToken);
            return result;
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException and not OperationCanceledException) {
            return new PdfRedactionBatchResult(OfficeWorkflowStatus.Failed, result.Items, result.PublishedAtomically, "Batch items completed, but the consolidated privacy-safe manifest could not be published: " + exception.GetType().Name + ".");
        }
    }

    private static async Task<BuiltRedactionBatch> BuildBatchItemsAsync(PdfRedactionBatchRequest batch, CancellationToken cancellationToken) {
        ValidateBatchRequest(batch);
        string inputRoot = Path.GetFullPath(batch.InputRoot);
        string evidenceRoot = Path.GetFullPath(batch.EvidenceRoot);
        string physicalEvidenceRoot = OfficeWorkflowPathIdentity.ResolvePhysicalPath(evidenceRoot);
        string? outputRoot = NormalizeOptionalPath(batch.OutputRoot);
        string? physicalOutputRoot = outputRoot is null ? null : OfficeWorkflowPathIdentity.ResolvePhysicalPath(outputRoot);
        string? decisionsRoot = NormalizeOptionalPath(batch.DecisionsRoot);
        string? physicalDecisionsRoot = decisionsRoot is null ? null : OfficeWorkflowPathIdentity.ResolvePhysicalPath(decisionsRoot);
        string manifestPath = Path.GetFullPath(batch.ManifestPath);
        var protectedPaths = batch.ProtectedInputPaths.Select(Path.GetFullPath).ToArray();
        string physicalInputRoot = OfficeWorkflowPathIdentity.ResolvePhysicalPath(inputRoot);
        var physicalProtectedInputs = protectedPaths.Select(OfficeWorkflowPathIdentity.ResolvePhysicalPath).ToList();
        string physicalManifestPath = Path.Combine(
            OfficeWorkflowPathIdentity.ResolvePhysicalPath(Path.GetDirectoryName(manifestPath)!),
            Path.GetFileName(manifestPath));
        if (IsPathWithin(physicalInputRoot, physicalManifestPath) ||
            IsPathWithin(inputRoot, manifestPath))
            throw new ArgumentException("The redaction batch manifest cannot replace an input.");

        string[] sourcePaths;
        if (batch.InputPaths.Count == 0) {
            sourcePaths = OfficeRuntimeCompatibility.EnumerateFiles(inputRoot, batch.SearchPattern, batch.RecurseSubdirectories)
                .Where(static path => string.Equals(Path.GetExtension(path), ".pdf", StringComparison.OrdinalIgnoreCase))
                .Select(Path.GetFullPath)
                .Take(batch.Limits.MaxBatchItems + 1)
                .OrderBy(path => OfficeRuntimeCompatibility.GetRelativePath(inputRoot, path), StringComparer.Ordinal)
                .ToArray();
        } else {
            if (batch.InputPaths.Count > batch.Limits.MaxBatchItems) throw new OfficeLimitExceededException("workflow", "MaxBatchItems", batch.Limits.MaxBatchItems, message: $"The redaction batch selected {batch.InputPaths.Count} items, above the configured {batch.Limits.MaxBatchItems}-item limit.");
            sourcePaths = batch.InputPaths
                .Select(relativePath => ResolveRelativePath(inputRoot, relativePath, "input"))
                .OrderBy(path => OfficeRuntimeCompatibility.GetRelativePath(inputRoot, path), StringComparer.Ordinal)
                .ToArray();
        }

        if (sourcePaths.Length > batch.Limits.MaxBatchItems) throw new OfficeLimitExceededException("workflow", "MaxBatchItems", batch.Limits.MaxBatchItems, message: $"The redaction batch selected {sourcePaths.Length} items, above the configured {batch.Limits.MaxBatchItems}-item limit.");
        EnsurePortableUniquePaths(sourcePaths, "Batch inputs");
        var requests = new PdfRedactionWorkflowRequest[sourcePaths.Length];
        var destinations = new List<string>(sourcePaths.Length * 2 + 1) { manifestPath };
        var physicalDestinations = new List<string>(sourcePaths.Length * 2 + 1) { physicalManifestPath };
        var physicalSources = new List<string>(sourcePaths.Length);
        var decisionPaths = new List<string>(sourcePaths.Length);
        for (int index = 0; index < sourcePaths.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            string sourcePath = sourcePaths[index];
            if (!File.Exists(sourcePath)) throw new FileNotFoundException("A selected redaction batch input was not found.", sourcePath);
            if (!string.Equals(Path.GetExtension(sourcePath), ".pdf", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("Every redaction batch input must be a PDF.");
            string physicalSourcePath = OfficeWorkflowPathIdentity.ResolvePhysicalPath(sourcePath);
            if (!IsPathWithin(physicalInputRoot, physicalSourcePath)) throw new ArgumentException("A selected redaction batch input physically escapes its configured input root.");
            physicalSources.Add(physicalSourcePath);
            string relativePath = OfficeRuntimeCompatibility.GetRelativePath(inputRoot, sourcePath);
            string relativeDirectory = Path.GetDirectoryName(relativePath) ?? string.Empty;
            string stem = Path.GetFileNameWithoutExtension(relativePath);
            string evidencePath = Path.Combine(evidenceRoot, relativeDirectory, stem + batch.EvidenceSuffix);
            string? outputPath = outputRoot is null ? null : Path.Combine(outputRoot, relativeDirectory, stem + batch.OutputSuffix);
            string? decisionsPath = decisionsRoot is null ? null : Path.Combine(decisionsRoot, relativeDirectory, stem + batch.DecisionsSuffix);
            string physicalEvidencePath = ResolveGeneratedPathWithinRoot(evidencePath, physicalEvidenceRoot, "evidence");
            string? physicalOutputPath = outputPath is null ? null : ResolveGeneratedPathWithinRoot(outputPath, physicalOutputRoot!, "output");
            if (decisionsPath is not null) {
                physicalProtectedInputs.Add(ResolveGeneratedPathWithinRoot(decisionsPath, physicalDecisionsRoot!, "decision"));
                decisionPaths.Add(decisionsPath);
            }
            PdfRedactionDecisionManifest? decisions = decisionsPath is null
                ? null
                : await ReadDecisionManifestAsync(decisionsPath, physicalDecisionsRoot!, cancellationToken).ConfigureAwait(false);
            destinations.Add(evidencePath);
            physicalDestinations.Add(physicalEvidencePath);
            if (outputPath is not null && batch.Mode == PdfRedactionWorkflowMode.ApplyAndVerify) {
                destinations.Add(outputPath);
                physicalDestinations.Add(physicalOutputPath!);
            }
            var itemProtectedPaths = protectedPaths.Append(sourcePath);
            if (decisionsPath is not null) itemProtectedPaths = itemProtectedPaths.Append(decisionsPath);
            requests[index] = new PdfRedactionWorkflowRequest {
                Id = "batch-" + ComputeSha256(System.Text.Encoding.UTF8.GetBytes(relativePath.Replace('\\', '/'))).Substring(0, 24),
                Mode = batch.Mode,
                InputPath = sourcePath,
                PhysicalInputRoot = physicalInputRoot,
                PhysicalOutputRoot = physicalOutputRoot,
                PhysicalOutputPublicationPath = physicalOutputPath,
                PhysicalEvidencePublicationPath = physicalEvidencePath,
                OutputPath = outputPath,
                EvidencePath = evidencePath,
                ProtectedInputPaths = itemProtectedPaths.ToArray(),
                Recipe = batch.Recipe,
                Decisions = decisions,
                OcrEngine = batch.OcrEngine,
                OcrOptions = batch.OcrOptions,
                OwnerPassword = batch.OwnerPassword,
                OutputEncryption = batch.OutputEncryption,
                OutputSigner = batch.OutputSigner,
                OutputSignatureOptions = batch.OutputSignatureOptions,
                OutputSignatureValidator = batch.OutputSignatureValidator,
                ExternalValidators = batch.ExternalValidators,
                FileConflict = batch.FileConflict,
                Limits = batch.Limits
            };
        }
        EnsurePortableUniquePaths(destinations, "Batch destinations");
        EnsurePortableUniquePaths(physicalDestinations, "Physical batch destinations");
        EnsurePortableUniquePaths(decisionPaths, "Batch decision inputs");
        EnsureDestinationsOutsideInputs(destinations, sourcePaths, protectedPaths.Concat(decisionPaths));
        foreach (string destination in physicalDestinations) {
            if (physicalSources.Concat(physicalProtectedInputs).Any(path =>
                string.Equals(destination, path, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("A physical redaction batch destination cannot replace a reviewed input.");
        }
        return new BuiltRedactionBatch(requests, physicalManifestPath);
    }

    private static async Task<PdfRedactionDecisionManifest> ReadDecisionManifestAsync(string path, string physicalRoot, CancellationToken cancellationToken) {
        byte[] bytes = await ReadFileBoundedAsync(path, 8L * 1024L * 1024L, cancellationToken, physicalRoot).ConfigureAwait(false);
        return JsonSerializer.Deserialize(bytes, PdfRedactionWorkflowJsonContext.Default.PdfRedactionDecisionManifest)
            ?? throw new JsonException("Redaction decision manifest was empty.");
    }

    private async Task<PdfRedactionBatchResult> RunContinuePerItemBatchAsync(
        PdfRedactionWorkflowRequest[] items,
        IProgress<OfficeWorkflowProgress>? progress,
        CancellationToken cancellationToken) {
        if (items.Length == 0) return new PdfRedactionBatchResult(OfficeWorkflowStatus.Completed, Array.Empty<PdfRedactionWorkflowResult>(), false, "The redaction batch was empty.");
        int maximumConcurrency = items.Min(static item => item.Limits.MaxConcurrency);
        var results = new PdfRedactionWorkflowResult[items.Length];
        using var gate = new SemaphoreSlim(maximumConcurrency, maximumConcurrency);
        Task[] tasks = items.Select((item, index) => Task.Run(async () => {
            await gate.WaitAsync(cancellationToken).ConfigureAwait(false);
            try {
                var itemProgress = progress is null ? null : new InlineProgress<OfficeWorkflowProgress>(value => progress.Report(
                    new OfficeWorkflowProgress(value.RequestId, value.Stage, $"{index + 1} of {items.Length} · {value.Message}", value.Fraction, (index + value.Fraction) / items.Length)));
                results[index] = await RunRedactionAsync(item, itemProgress, cancellationToken).ConfigureAwait(false);
            } finally {
                gate.Release();
            }
        }, CancellationToken.None)).ToArray();
        try {
            await Task.WhenAll(tasks).ConfigureAwait(false);
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            for (int index = 0; index < results.Length; index++) results[index] ??= FailedRedactionResult(items[index], OfficeWorkflowStatus.Canceled, "Redaction batch cancelled.", "Cancelled", OfficeDiagnosticSeverity.Information);
        }
        OfficeWorkflowStatus status = cancellationToken.IsCancellationRequested
            ? OfficeWorkflowStatus.Canceled
            : results.All(static result => result.Succeeded) ? OfficeWorkflowStatus.Completed : OfficeWorkflowStatus.Failed;
        int succeeded = results.Count(static result => result.Succeeded);
        return new PdfRedactionBatchResult(status, results, false, $"Published {succeeded} of {results.Length} redaction workflow item(s) independently.");
    }

    private static void ValidateBatchRequest(PdfRedactionBatchRequest batch) {
        if (!string.Equals(batch.Schema, PdfRedactionBatchRequest.CurrentSchema, StringComparison.Ordinal)) throw new ArgumentException("Unsupported redaction batch request schema.");
        if (!OfficeRuntimeCompatibility.IsDefined(batch.Mode) || !OfficeRuntimeCompatibility.IsDefined(batch.PublicationPolicy) || !OfficeRuntimeCompatibility.IsDefined(batch.FileConflict)) throw new ArgumentException("The redaction batch contains an undefined mode or policy.");
        if (batch.FileConflict == OfficeFileConflictPolicy.Rename) throw new ArgumentException("Redaction batches require Fail or Replace conflict policy.");
        if ((batch.InputRoot == null || string.IsNullOrWhiteSpace(batch.InputRoot)) || !Directory.Exists(batch.InputRoot)) throw new DirectoryNotFoundException("Redaction batch input root was not found.");
        if (batch.InputPaths is null || batch.ProtectedInputPaths is null || batch.ExternalValidators is null || batch.Recipe is null || batch.Limits is null) throw new ArgumentException("Redaction batch collections, recipe, and limits cannot be null.");
        if (batch.Limits.MaxBatchItems <= 0 || batch.Limits.MaxBatchItems > 10_000 || batch.Limits.MaxConcurrency <= 0 || batch.Limits.MaxConcurrency > 32 || batch.Limits.MaxBatchPreparedBytes <= 0 || batch.Limits.MaxEvidenceBytes <= 0) throw new ArgumentOutOfRangeException(nameof(batch.Limits), "Redaction batch limits require 1 through 10,000 items, 1 through 32 workers, and positive prepared/evidence byte budgets.");
        if ((batch.EvidenceRoot == null || string.IsNullOrWhiteSpace(batch.EvidenceRoot)) || (batch.ManifestPath == null || string.IsNullOrWhiteSpace(batch.ManifestPath))) throw new ArgumentException("Redaction batches require EvidenceRoot and ManifestPath.");
        if (batch.Mode != PdfRedactionWorkflowMode.PlanOnly && ((batch.OutputRoot == null || string.IsNullOrWhiteSpace(batch.OutputRoot)) || (batch.DecisionsRoot == null || string.IsNullOrWhiteSpace(batch.DecisionsRoot)))) throw new ArgumentException("Apply and verify batches require OutputRoot and DecisionsRoot.");
        ValidateBatchSuffix(batch.OutputSuffix, nameof(batch.OutputSuffix));
        ValidateBatchSuffix(batch.EvidenceSuffix, nameof(batch.EvidenceSuffix));
        ValidateBatchSuffix(batch.DecisionsSuffix, nameof(batch.DecisionsSuffix));
        if ((batch.SearchPattern == null || string.IsNullOrWhiteSpace(batch.SearchPattern)) || batch.SearchPattern.IndexOfAny(new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar }) >= 0 || batch.SearchPattern.Contains("..", StringComparison.Ordinal)) throw new ArgumentException("Redaction batch SearchPattern must be one file-name pattern without directory traversal.");
        string inputRoot = OfficeWorkflowPathIdentity.ResolvePhysicalPath(batch.InputRoot);
        foreach (string generatedRoot in new[] { batch.OutputRoot, batch.EvidenceRoot }.Where(static path => !(path == null || string.IsNullOrWhiteSpace(path)))!) {
            if (OfficeWorkflowPathIdentity.IsSameOrDescendant(OfficeWorkflowPathIdentity.ResolvePhysicalPath(generatedRoot!), inputRoot)) throw new ArgumentException("Redaction output and evidence roots cannot be physically inside the input root.");
        }
        if (OfficeWorkflowPathIdentity.IsSameOrDescendant(OfficeWorkflowPathIdentity.ResolvePhysicalPath(batch.ManifestPath), inputRoot)) throw new ArgumentException("The redaction batch manifest cannot be physically inside the input root.");
    }

    private static void ValidateBatchSuffix(string suffix, string parameterName) {
        if ((suffix == null || string.IsNullOrWhiteSpace(suffix)) || suffix.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || suffix.IndexOfAny(new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar, '*', '?' }) >= 0) throw new ArgumentException("Batch suffixes must be non-empty file-name suffixes.", parameterName);
    }

    private static string ResolveRelativePath(string root, string relativePath, string kind) {
        if ((relativePath == null || string.IsNullOrWhiteSpace(relativePath)) || Path.IsPathRooted(relativePath)) throw new ArgumentException($"Batch {kind} paths must be non-empty and relative to their configured root.");
        string resolved = Path.GetFullPath(Path.Combine(root, relativePath));
        if (!IsPathWithin(root, resolved)) throw new ArgumentException($"Batch {kind} path escapes its configured root.");
        return resolved;
    }

    private static bool IsPathWithin(string root, string candidate) {
        string relative = OfficeRuntimeCompatibility.GetRelativePath(root, candidate);
        return !Path.IsPathRooted(relative) && relative != ".." && !relative.StartsWith(".." + Path.DirectorySeparatorChar, StringComparison.Ordinal) && !relative.StartsWith(".." + Path.AltDirectorySeparatorChar, StringComparison.Ordinal);
    }

    private static string ResolveGeneratedPathWithinRoot(string path, string physicalRoot, string kind) {
        string physicalPath = OfficeWorkflowPathIdentity.ResolvePhysicalPath(path);
        if (!IsPathWithin(physicalRoot, physicalPath)) throw new ArgumentException($"A redaction batch {kind} path physically escapes its configured root.");
        return physicalPath;
    }

    private static void EnsurePortableUniquePaths(IEnumerable<string> paths, string kind) {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string path in paths) {
            string key = Path.GetFullPath(path).Replace(Path.AltDirectorySeparatorChar, Path.DirectorySeparatorChar).TrimEnd(Path.DirectorySeparatorChar);
            if (!seen.Add(key)) throw new ArgumentException(kind + " collide under portable case-insensitive path semantics.");
        }
    }

    private static void EnsureDestinationsOutsideInputs(IEnumerable<string> destinations, IEnumerable<string> inputs, IEnumerable<string> protectedInputs) {
        string[] forbidden = inputs.Concat(protectedInputs).Select(Path.GetFullPath).ToArray();
        foreach (string destination in destinations) {
            if (forbidden.Any(path => OfficeWorkflowPathIdentity.AreEquivalentWithPortableFallback(destination, path))) throw new ArgumentException("A redaction batch destination cannot replace a source, decision, manifest definition, or protected host input.");
        }
    }

    private sealed record BuiltRedactionBatch(PdfRedactionWorkflowRequest[] Items, string PhysicalManifestPath);
}
