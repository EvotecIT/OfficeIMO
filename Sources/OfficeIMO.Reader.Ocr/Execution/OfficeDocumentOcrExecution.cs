using System.Globalization;
using OfficeIMO.Ocr;

namespace OfficeIMO.Reader;

/// <summary>Runs optional OCR engines against bounded Reader candidates and merges recognized text.</summary>
public static partial class OfficeDocumentOcrExecutionExtensions {
    /// <summary>
    /// Executes an OCR engine over validated candidate assets, preserves deterministic result order, and enriches the document.
    /// </summary>
    public static async Task<OfficeDocumentOcrExecutionResult> ApplyOcrAsync(
        this OfficeDocumentReadResult document,
        IOcrEngine engine,
        OfficeDocumentOcrExecutionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(engine);

        ExecutionOptionsSnapshot effective = ExecutionOptionsSnapshot.Create(options);
        return await ApplyOcrDocumentAsync(document, OcrEngineRunner.CreateExecution(engine), effective,
            new ExecutionBudget(effective), new TimedOutOcrOperationTracker(), "root", document.Source?.Path,
            cancellationToken).ConfigureAwait(false);
    }

    private static async Task<OfficeDocumentOcrExecutionResult> ApplyOcrDocumentAsync(
        OfficeDocumentReadResult document, OcrEngineExecution engineExecution, ExecutionOptionsSnapshot effective,
        ExecutionBudget budget, TimedOutOcrOperationTracker timedOutOperations, string documentId,
        string? documentPath, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string engineId = engineExecution.Id;
        IReadOnlyList<OfficeDocumentOcrCandidate> candidates = OfficeDocumentOcrCandidates.Collect(document);
        IReadOnlyList<OfficeDocumentAsset> assets = (document.Assets ?? Array.Empty<OfficeDocumentAsset>())
            .Concat((document.Pages ?? Array.Empty<OfficeDocumentPage>()).SelectMany(page => page.Assets ?? Array.Empty<OfficeDocumentAsset>())).ToArray();
        OcrEngineCapabilities capabilities = engineExecution.Capabilities;
        var diagnostics = new List<OfficeDocumentDiagnostic>();
        int selectedCount = Math.Min(candidates.Count, effective.MaxCandidates - budget.SelectedCandidates);
        List<CandidateJob> jobs = BuildJobs(document, candidates, assets, capabilities, engineId, effective, budget, diagnostics, cancellationToken);
        int degree = capabilities.SupportsConcurrentRequests ? Math.Min(effective.MaxDegreeOfParallelism, Math.Max(1, jobs.Count)) : 1;

        var recognitions = new List<OfficeDocumentOcrRecognition>(jobs.Count);
        var recognizedText = new List<OfficeDocumentOcrTextResult>(jobs.Count);
        int failedCount = 0;
        int emptyCount = 0;
        int attemptedCount = 0;
        long inputBytes = 0;
        void AddStraighteningLimit(CandidateJob job) => diagnostics.Add(BuildDiagnostic(job.Candidate, job.Asset, engineId, OfficeDiagnosticSeverity.Information,
            OfficeDocumentDiagnosticCategory.Limit, "ocr-straightening-limit",
            "The image may still lean or be turned, because a pixel, memory or input limit kept it from being straightened further or read again.", true));
        void Accept(CandidateOutcome outcome) {
            cancellationToken.ThrowIfCancellationRequested();
            inputBytes += outcome.InputBytes;
            if (outcome.WasAttempted) attemptedCount++;
            if (outcome.FailureDiagnostic != null) {
                if (outcome.WasAttempted) failedCount++;
                diagnostics.Add(outcome.FailureDiagnostic);
                if (outcome.ExceedsStraighteningLimits) AddStraighteningLimit(outcome.Job);
                return;
            }

            OcrResult engineResult = outcome.Result ?? new OcrResult();
            int diagnosticStart = diagnostics.Count;
            NormalizeEngineResult(engineResult, engineId, effective, budget, outcome.Job.Candidate, diagnostics, cancellationToken);
            outcome.Straightened?.MapSpansToSource();
            if (outcome.Job.Prepared != null) MapSpansToSource(engineResult, outcome.Job.Prepared, outcome.Job.Candidate.Region is { Width: > 0D, Height: > 0D });
            bool normalizationLoss = diagnostics.Skip(diagnosticStart).Any(item => item.Severity != OfficeDiagnosticSeverity.Information);
            budget.Consume(engineResult);
            recognitions.Add(new OfficeDocumentOcrRecognition {
                DocumentId = documentId,
                DocumentPath = documentPath,
                CandidateId = outcome.Job.Candidate.Id,
                AssetId = outcome.Job.Asset.Id,
                Result = engineResult
            });
            diagnostics.AddRange((engineResult.Diagnostics ?? Array.Empty<OcrDiagnostic>())
                .Where(static diagnostic => diagnostic != null)
                .Select(diagnostic => MapProviderDiagnostic(diagnostic, engineId, outcome.Job.Candidate)));
            if (outcome.Straightened?.Describe() is string straightening) {
                diagnostics.Add(BuildDiagnostic(outcome.Job.Candidate, outcome.Job.Asset, engineId, OfficeDiagnosticSeverity.Information,
                    OfficeDocumentDiagnosticCategory.Ocr, "ocr-image-straightened", straightening, true));
            }
            if (outcome.ExceedsStraighteningLimits) AddStraighteningLimit(outcome.Job);
            if (string.IsNullOrWhiteSpace(engineResult.Text)) {
                emptyCount++;
                diagnostics.Add(BuildDiagnostic(
                    outcome.Job.Candidate,
                    outcome.Job.Asset,
                    engineId,
                    OfficeDiagnosticSeverity.Warning,
                    OfficeDocumentDiagnosticCategory.Ocr,
                    "ocr-empty-result",
                    "The OCR engine completed without recognized text.",
                    true));
                return;
            }

            recognizedText.Add(new OfficeDocumentOcrTextResult {
                CandidateId = outcome.Job.Candidate.Id,
                Text = engineResult.Text,
                Confidence = engineResult.Confidence,
                Language = engineResult.Language,
                Provider = engineResult.Provider,
                Model = engineResult.Model,
                Recognition = CaptureRecognitionEvidence(engineResult, normalizationLoss)
            });
        }

        await ExecuteCandidatesAsync(document, engineExecution, engineId, jobs, effective, budget, degree,
            timedOutOperations, documentPath, Accept, cancellationToken).ConfigureAwait(false);

        OfficeDocumentOcrEnrichmentResult enrichment = document.ApplyOcrResults(recognizedText, effective.EnrichmentOptions);
        OfficeDocumentReadResult enriched = enrichment.Document;
        enriched.CapabilitiesUsed = AppendCapabilities(enriched.CapabilitiesUsed, engineId);
        enriched.Diagnostics = (enriched.Diagnostics ?? Array.Empty<OfficeDocumentDiagnostic>()).Concat(diagnostics).ToArray();
        int skippedCount = candidates.Count - attemptedCount;
        var report = new OfficeDocumentOcrExecutionReport {
            EngineId = engineId,
            DocumentCount = 1,
            CandidateCount = candidates.Count,
            SelectedCandidateCount = selectedCount,
            AttemptedCandidateCount = attemptedCount,
            RecognizedCandidateCount = recognizedText.Count,
            EmptyCandidateCount = emptyCount,
            SkippedCandidateCount = skippedCount,
            FailedCandidateCount = failedCount,
            LineSpanCount = CountSpans(recognitions, OcrTextSpanLevel.Line),
            WordSpanCount = CountSpans(recognitions, OcrTextSpanLevel.Word),
            CharacterSpanCount = CountSpans(recognitions, OcrTextSpanLevel.Character),
            InputBytes = inputBytes,
            EffectiveDegreeOfParallelism = attemptedCount == 0 ? 0 : degree
        };
        enriched.Metadata = BuildExecutionMetadata(enriched.Metadata, report);

        return new OfficeDocumentOcrExecutionResult {
            Document = enriched,
            Recognitions = recognitions,
            Diagnostics = diagnostics,
            Report = report
        };
    }

    private static async Task ExecuteCandidatesAsync(
        OfficeDocumentReadResult document, OcrEngineExecution engineExecution, string engineId,
        IReadOnlyList<CandidateJob> jobs, ExecutionOptionsSnapshot options, ExecutionBudget budget,
        int degree, TimedOutOcrOperationTracker timedOutOperations, string? documentPath, Action<CandidateOutcome> accept,
        CancellationToken cancellationToken) {
        var running = new List<Task<CandidateOutcome>>(degree);
        int nextJob = 0;
        try {
            while (nextJob < jobs.Count || running.Count > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                Task<CandidateOutcome>? fault = running.FirstOrDefault(task => task.IsFaulted || task.IsCanceled);
                if (fault != null) await fault.ConfigureAwait(false);
                while (nextJob < jobs.Count && running.Count < degree) {
                    if (!budget.CanRecognize) {
                        CandidateJob skipped = jobs[nextJob++];
                        accept(CandidateOutcome.Skipped(skipped, BuildDiagnostic(skipped.Candidate, skipped.Asset, engineId,
                            OfficeDiagnosticSeverity.Warning, OfficeDocumentDiagnosticCategory.Limit,
                            budget.RemainingTime <= TimeSpan.Zero ? "ocr-total-time-limit" : budget.EngineStoppedAnswering ? "ocr-engine-timeout" : "ocr-total-text-limit",
                            budget.RemainingTime <= TimeSpan.Zero
                                ? "OCR was not started because TotalTimeout (" + options.TotalTimeout + ") was reached."
                                : budget.EngineStoppedAnswering
                                ? "OCR was not started because the engine did not answer " + ExecutionBudget.MaxTimeoutsInARow + " times in a row."
                                : "OCR was not started because MaxTotalRecognizedCharacters (" + options.MaxTotalRecognizedCharacters + ") was reached.", true)));
                    } else {
                        running.Add(ExecuteCandidateAsync(document, engineExecution, engineId, jobs[nextJob++], options,
                            budget, timedOutOperations, documentPath, cancellationToken));
                    }
                }
                if (running.Count == 0) continue;
                // Bound retained raw responses to the in-flight window; normalize in source order.
                CandidateOutcome outcome = await running[0].ConfigureAwait(false);
                running.RemoveAt(0);
                accept(outcome);
            }
        } catch {
            await AwaitRemainingCandidatesAsync(running).ConfigureAwait(false);
            throw;
        }
    }

    private static async Task AwaitRemainingCandidatesAsync(IEnumerable<Task<CandidateOutcome>> running) {
        try {
            await Task.WhenAll(running).ConfigureAwait(false);
        } catch {
            // Preserve the first fail-fast exception after observing every already-started candidate.
        }
    }

    private static async Task<CandidateOutcome> ExecuteCandidateAsync(
        OfficeDocumentReadResult document,
        OcrEngineExecution engineExecution,
        string engineId,
        CandidateJob job,
        ExecutionOptionsSnapshot options,
        ExecutionBudget budget,
        TimedOutOcrOperationTracker timedOutOperations,
        string? documentPath, CancellationToken cancellationToken) {
        long inputBytes = 0;
        OcrStraightening? straightening = null;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            TimeSpan settleTime = budget.RemainingTime < options.CandidateTimeout ? budget.RemainingTime : options.CandidateTimeout;
            if (!await timedOutOperations.WaitUntilSettledAsync(settleTime, cancellationToken).ConfigureAwait(false)) {
                budget.MarkTimeout();
                return CandidateOutcome.Skipped(job, BuildDiagnostic(
                    job.Candidate,
                    job.Asset,
                    engineId,
                    OfficeDiagnosticSeverity.Error,
                    OfficeDocumentDiagnosticCategory.Ocr,
                    "ocr-engine-timeout",
                    "OCR was not started because an earlier provider call exceeded its execution timeout and is still running.",
                    true));
            }
            var request = new OcrRequest {
                Payload = job.Prepared == null ? job.Payload.ToArray() : job.Payload,
                MediaType = job.Prepared?.MediaType ?? job.Asset.MediaType ?? string.Empty,
                FileName = job.Prepared == null ? job.Asset.FileName : Path.ChangeExtension(job.Asset.FileName, job.Prepared.Extension),
                SourceId = document.Source?.SourceId,
                SourceName = documentPath,
                CandidateId = job.Candidate.Id,
                CandidateKind = job.Candidate.Kind,
                PageNumber = job.Candidate.Location?.PageNumber,
                PixelWidth = job.Prepared?.Width ?? job.Asset.Width,
                PixelHeight = job.Prepared?.Height ?? job.Asset.Height,
                Region = ToOcrRegion(job.Candidate.Region),
                RegionCoordinateUnit = OcrCoordinateUnit.Points,
                Language = options.Language,
                ProviderOptions = options.ProviderOptions
            };
            bool totalDeadline = false;
            try {
                if (!options.StraightenScans) return CandidateOutcome.Success(job, await RecognizeAsync(request, cancellationToken).ConfigureAwait(false), inputBytes);
                straightening = new OcrStraightening(engineExecution, RecognizeAsync) {
                    MaximumPayloadBytes = options.MaxInputBytesPerCandidate,
                    TryReserveBytes = budget.TryReserveInputBytes
                };
                OcrStraightenedResult straightened = await straightening.RecognizeAsync(request, knownTurns: null, cancellationToken).ConfigureAwait(false);
                return CandidateOutcome.Success(job, straightened.Result, inputBytes, straightened);
            } catch (OcrEngineTimeoutException exception) {
                if (options.ContinueOnError) {
                    OfficeDocumentDiagnostic diagnostic = BuildDiagnostic(
                        job.Candidate,
                        job.Asset,
                        engineId,
                        OfficeDiagnosticSeverity.Error,
                        OfficeDocumentDiagnosticCategory.Ocr,
                        totalDeadline ? "ocr-total-time-limit" : "ocr-engine-timeout",
                        totalDeadline
                            ? "OCR exceeded the execution TotalTimeout (" + options.TotalTimeout + ")."
                            : exception.ProviderCallStarted
                            ? "OCR engine exceeded CandidateTimeout (" + options.CandidateTimeout + ")."
                            : "OCR was not started because the shared engine remained busy through CandidateTimeout (" + options.CandidateTimeout + ").",
                        true);
                    return exception.ProviderCallStarted || inputBytes > 0
                        ? CandidateOutcome.Failure(job, diagnostic, inputBytes, straightening?.ExceedsLimits == true)
                        : CandidateOutcome.Skipped(job, diagnostic);
                }
                throw;
            }

            // Straightening can ask the engine for the orientation first or recognize a turned image again. Each is a call of its own.
            async Task<OcrResult> RecognizeAsync(OcrRequest call, CancellationToken token) {
                if (inputBytes > 0 && !await timedOutOperations.WaitUntilSettledAsync(budget.RemainingTime < options.CandidateTimeout ? budget.RemainingTime : options.CandidateTimeout, token).ConfigureAwait(false)) {
                    budget.MarkTimeout();
                    throw new OcrEngineTimeoutException(engineId, options.CandidateTimeout, providerCallStarted: false);
                }
                TimeSpan timeout = budget.RemainingTime;
                totalDeadline = timeout <= options.CandidateTimeout;
                if (timeout > options.CandidateTimeout) timeout = options.CandidateTimeout;
                if (timeout <= TimeSpan.Zero) timeout = TimeSpan.FromTicks(1);
                inputBytes += call.Payload.LongLength;
                try {
                    // Each retained diagnostic can have one empty key; other unique keys consume characters.
                    OcrResult result = await engineExecution.RecognizeAsync(
                        call,
                        timeout,
                        new OcrResultCaptureLimits(options.MaxSpansPerCandidate, options.MaxProviderDiagnosticsPerCandidate,
                            (int)Math.Min(options.MaxProviderDiagnosticAttributesPerCandidate, (long)options.MaxProviderDiagnosticAttributeCharactersPerCandidate + options.MaxProviderDiagnosticsPerCandidate)),
                        token).ConfigureAwait(false);
                    budget.MarkAnswered();
                    return result;
                } catch (OcrEngineTimeoutException exception) {
                    if (!exception.ProviderCallStarted) inputBytes -= call.Payload.LongLength;
                    timedOutOperations.MarkTimedOut(exception.Settlement);
                    budget.MarkTimeout();
                    if (totalDeadline) budget.MarkDeadlineExpired();
                    throw;
                }
            }
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            throw;
        } catch (Exception exception) when (options.ContinueOnError && exception is not OutOfMemoryException && exception is not StackOverflowException) {
            return CandidateOutcome.Failure(job, BuildDiagnostic(
                job.Candidate,
                job.Asset,
                engineId,
                OfficeDiagnosticSeverity.Error,
                OfficeDocumentDiagnosticCategory.Ocr,
                "ocr-engine-failed",
                "OCR engine failed for this candidate. Check the configured provider and its private logs.",
                true,
                new Dictionary<string, string>(StringComparer.Ordinal) { ["exceptionType"] = exception.GetType().FullName ?? exception.GetType().Name }), inputBytes, straightening?.ExceedsLimits == true);
        }
    }

    private static IReadOnlyList<string> AppendCapabilities(IReadOnlyList<string>? existing, string engineId) {
        return (existing ?? Array.Empty<string>())
            .Concat(new[] { "officeimo.reader.ocr-execution", "officeimo.reader.ocr-engine." + NormalizeCapabilityToken(engineId) })
            .Where(static value => !string.IsNullOrWhiteSpace(value))
            .Distinct(StringComparer.Ordinal)
            .ToArray();
    }

    private static string NormalizeCapabilityToken(string value) {
        char[] chars = value.Trim().ToLowerInvariant().Select(static ch => char.IsLetterOrDigit(ch) ? ch : '-').ToArray();
        return new string(chars).Trim('-');
    }

    private static IReadOnlyList<OfficeDocumentMetadataEntry> BuildExecutionMetadata(
        IReadOnlyList<OfficeDocumentMetadataEntry>? existing,
        OfficeDocumentOcrExecutionReport report) {
        var entries = (existing ?? Array.Empty<OfficeDocumentMetadataEntry>())
            .Where(static entry => !entry.Id.StartsWith("reader-ocr-execution-", StringComparison.Ordinal))
            .ToList();
        AddExecutionCount(entries, "document-count", "DocumentCount", report.DocumentCount);
        AddExecutionCount(entries, "skipped-document-count", "SkippedDocumentCount", report.SkippedDocumentCount);
        AddExecutionCount(entries, "candidate-count", "CandidateCount", report.CandidateCount);
        AddExecutionCount(entries, "attempted-count", "AttemptedCount", report.AttemptedCandidateCount);
        AddExecutionCount(entries, "recognized-count", "RecognizedCount", report.RecognizedCandidateCount);
        AddExecutionCount(entries, "empty-count", "EmptyCount", report.EmptyCandidateCount);
        AddExecutionCount(entries, "skipped-count", "SkippedCount", report.SkippedCandidateCount);
        AddExecutionCount(entries, "failed-count", "FailedCount", report.FailedCandidateCount);
        AddExecutionCount(entries, "line-span-count", "LineSpanCount", report.LineSpanCount);
        AddExecutionCount(entries, "word-span-count", "WordSpanCount", report.WordSpanCount);
        AddExecutionCount(entries, "character-span-count", "CharacterSpanCount", report.CharacterSpanCount);
        entries.Add(new OfficeDocumentMetadataEntry {
            Id = "reader-ocr-execution-input-bytes",
            Category = "reader.ocr.execution",
            Name = "InputBytes",
            Value = report.InputBytes.ToString(CultureInfo.InvariantCulture),
            ValueType = "number",
            Attributes = new Dictionary<string, string>(StringComparer.Ordinal) { ["engine"] = report.EngineId }
        });
        return entries;
    }

    private static void AddExecutionCount(List<OfficeDocumentMetadataEntry> entries, string idSuffix, string name, int value) {
        entries.Add(new OfficeDocumentMetadataEntry {
            Id = "reader-ocr-execution-" + idSuffix,
            Category = "reader.ocr.execution",
            Name = name,
            Value = value.ToString(CultureInfo.InvariantCulture),
            ValueType = "count"
        });
    }

    private static int CountSpans(IReadOnlyList<OfficeDocumentOcrRecognition> recognitions, OcrTextSpanLevel level) {
        return recognitions.Sum(recognition => (recognition.Result.Spans ?? Array.Empty<OcrTextSpan>()).Count(span => span.Level == level));
    }

    private sealed class CandidateJob {
        internal CandidateJob(int index, OfficeDocumentOcrCandidate candidate, OfficeDocumentAsset asset, byte[] payload, ReaderRecognitionImage? prepared) {
            Index = index;
            Candidate = candidate;
            Asset = asset;
            Payload = payload;
            Prepared = prepared;
        }

        internal int Index { get; }
        internal OfficeDocumentOcrCandidate Candidate { get; }
        internal OfficeDocumentAsset Asset { get; }
        internal byte[] Payload { get; }

        /// <summary>The picture in the payload when it is not the asset itself.</summary>
        internal ReaderRecognitionImage? Prepared { get; }
    }

    private sealed class CandidateOutcome {
        private CandidateOutcome(CandidateJob job, OcrResult? result, OfficeDocumentDiagnostic? failureDiagnostic, bool wasAttempted, long inputBytes = 0, OcrStraightenedResult? straightened = null, bool exceedsStraighteningLimits = false) {
            ExceedsStraighteningLimits = exceedsStraighteningLimits;
            InputBytes = inputBytes;
            Straightened = straightened;
            Job = job;
            Result = result;
            FailureDiagnostic = failureDiagnostic;
            WasAttempted = wasAttempted;
        }

        internal CandidateJob Job { get; }
        internal OcrResult? Result { get; }
        internal OfficeDocumentDiagnostic? FailureDiagnostic { get; }
        internal bool WasAttempted { get; }
        internal long InputBytes { get; }
        internal OcrStraightenedResult? Straightened { get; }
        internal bool ExceedsStraighteningLimits { get; }

        internal static CandidateOutcome Success(CandidateJob job, OcrResult result, long inputBytes, OcrStraightenedResult? straightened = null) => new CandidateOutcome(job, result, null, true, inputBytes, straightened, straightened?.ExceedsLimits == true);
        internal static CandidateOutcome Failure(CandidateJob job, OfficeDocumentDiagnostic diagnostic, long inputBytes, bool exceedsStraighteningLimits) =>
            new CandidateOutcome(job, null, diagnostic, true, inputBytes, exceedsStraighteningLimits: exceedsStraighteningLimits);
        internal static CandidateOutcome Skipped(CandidateJob job, OfficeDocumentDiagnostic diagnostic) => new CandidateOutcome(job, null, diagnostic, false);
    }

}
