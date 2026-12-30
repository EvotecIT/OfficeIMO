using OfficeIMO.Internal;
using OfficeIMO.Ocr;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    /// <summary>Runs an ordered OCR session with one caller-owned engine and at most one active recognition/review.</summary>
    /// <remarks>Requests are snapshotted before execution. Every selected source is protected from every output,
    /// destinations must be distinct, and failures do not repeat completed items. Cancellation returns explicit
    /// cancelled results for unstarted items; it does not roll back already published outputs. An uncertain
    /// output stops the remaining items. Pass previously completed output locations in protectedOutputPaths
    /// when retrying a subset so deferred provider destinations cannot overwrite those outputs. Pass every
    /// retained session source through protectedInputs, including provider access, when executing only a subset.</remarks>
    public async Task<IReadOnlyList<OfficeOcrSessionResult>> RunOcrSessionAsync(IEnumerable<OfficeOcrSessionRequest> requests,
        IOcrEngine engine, IProgress<OfficeWorkflowProgress>? progress = null,
        IProgress<OfficeOcrSessionResult>? resultsProgress = null,
        IReadOnlyList<string>? protectedOutputPaths = null, IReadOnlyList<OfficeWorkflowProtectedSource>? protectedInputs = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(requests);
        ArgumentNullException.ThrowIfNull(engine);
        if (protectedOutputPaths?.Count > MaxBatchRequestCount) throw new ArgumentException("The protected output list exceeds the session item limit.");
        var publishedOutputs = new WorkflowFileIndex();
        foreach (string retained in protectedOutputPaths ?? []) publishedOutputs.Add(retained);
        if (protectedInputs?.Count > MaxBatchRequestCount) throw new ArgumentException("The protected input list exceeds the session item limit.");
        var retainedInputs = protectedInputs?.Select(input => {
            ArgumentNullException.ThrowIfNull(input);
            return (Location: input.Location, Stream: input.InputStream);
        }).ToArray() ?? [];
        var batch = new List<OfficeOcrSessionRequest>();
        foreach (var request in requests) {
            cancellationToken.ThrowIfCancellationRequested();
            if (batch.Count >= MaxBatchRequestCount) throw new ArgumentException("The OCR session exceeds the batch item limit.");
            ArgumentNullException.ThrowIfNull(request);
            batch.Add(SnapshotOcrSessionItem(request));
        }
        if (batch.Select(item => item.Id).Distinct(StringComparer.Ordinal).Count() != batch.Count)
            throw new ArgumentException("OCR session item ids must be unique.");
        var sources = batch.Select(item => (
            Location: OfficeStorageIdentity.Normalize(item.Pdf?.InputPath ?? item.Image!.InputPath),
            Stream: item.Pdf?.InputStream ?? item.Image?.InputStream)).Concat(retainedInputs).ToArray();
        var accesses = sources.Where(item => item.Stream is not null)
            .GroupBy(item => item.Location, StringComparer.Ordinal)
            .Select(group => new WorkflowSourceAccess(group.Key, group.First().Stream!)).ToArray();
        string[] scopedSources = accesses.Select(access => access.Location).ToArray();
        var scopedLocations = scopedSources.ToHashSet(StringComparer.Ordinal);
        var localSources = new WorkflowFileIndex();
        foreach (string location in sources.Select(item => item.Location).Where(location => !scopedLocations.Contains(location)).Distinct(StringComparer.Ordinal)) {
            cancellationToken.ThrowIfCancellationRequested();
            localSources.AddSource(location);
        }
        var destinations = batch.Select(item => {
            var output = item.Pdf?.OutputStream ?? item.Image?.OutputStream;
            return (Location: OfficeStorageIdentity.Normalize(item.Pdf?.OutputPath ?? item.Image!.OutputPath),
                PendingName: output?.PrepareDestination is not null ? output.Name : null);
        }).ToArray();
        // Deferred children can share a parent location before creation. Actual destinations
        // are still checked against earlier outputs by the publication guard after creation.
        foreach (var shared in destinations.GroupBy(item => OfficeStorageIdentity.GetLocalPath(item.Location) is { } local
                     ? OfficePathIdentity.GetPathIdentityKey(local) : item.Location, StringComparer.Ordinal)) {
            string?[] names = shared.Select(item => item.PendingName).ToArray();
            if (names.Length > 1 && (names.Contains(null) || names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Length))
                throw new ArgumentException("OCR session outputs must have distinct destinations.");
        }
        var results = new List<OfficeOcrSessionResult>(batch.Count);
        bool stoppedForUncertainOutput = false;
        for (int index = 0; index < batch.Count; index++) {
            var item = batch[index];
            if (cancellationToken.IsCancellationRequested || stoppedForUncertainOutput) {
                results.Add(new(item.Id, OfficeWorkflowStatus.Canceled, null,
                    stoppedForUncertainOutput ? "Not started because an earlier output needs checking. Completed outputs were retained."
                        : "Cancelled before this item started; completed outputs were retained.", []));
                resultsProgress?.Report(results[results.Count - 1]);
                continue;
            }
            progress?.Report(new OfficeWorkflowProgress(item.Id, "execute", "Recognizing and reviewing the next input.", 0, (double)index / batch.Count));
            bool dispatched = false;
            try {
                if (item.Pdf is { } pdf) {
                    pdf.PublicationGuard = new WorkflowScopedSourcePublicationGuard(Separate(pdf.PublicationGuard),
                        ScopedAndOwn(pdf.InputPath), accesses, pdf.OutputStream, allowMissingLocalSources: true);
                    dispatched = true;
                    var result = await MakePdfSearchableAsync(pdf, engine, cancellationToken).ConfigureAwait(false);
                    results.Add(new(item.Id, result.Status, result.OutputPath, result.Summary, result.Diagnostics, result.Recovery));
                } else {
                    var image = item.Image!;
                    image.PublicationGuard = new WorkflowScopedSourcePublicationGuard(Separate(image.PublicationGuard),
                        ScopedAndOwn(image.InputPath), accesses, image.OutputStream, allowMissingLocalSources: true);
                    dispatched = true;
                    var result = await RecognizeImageAsync(image, engine, cancellationToken).ConfigureAwait(false);
                    results.Add(new(item.Id, result.Status, result.OutputPath, result.Summary, result.Diagnostics, result.Recovery));
                }
            } catch (Exception error) when (error is not OutOfMemoryException and not StackOverflowException) {
                results.Add(new(item.Id, dispatched ? OfficeWorkflowStatus.Unconfirmed
                    : cancellationToken.IsCancellationRequested ? OfficeWorkflowStatus.Canceled : OfficeWorkflowStatus.Failed,
                    null, error.Message, [WorkflowDiagnostics.Create("OcrSessionItemFailed", error.Message, OfficeDiagnosticSeverity.Error)]));
            }
            if (results[results.Count - 1].OutputPath is { } publishedOutput) publishedOutputs.Add(publishedOutput);
            stoppedForUncertainOutput = results[results.Count - 1].Status == OfficeWorkflowStatus.Unconfirmed;
            resultsProgress?.Report(results[results.Count - 1]);
            progress?.Report(new OfficeWorkflowProgress(item.Id, "complete", results[results.Count - 1].Summary, 1, (double)(index + 1) / batch.Count));
        }
        return results.AsReadOnly();

        IOfficePublicationGuard Separate(IOfficePublicationGuard? host) =>
            new SeparateFilePublicationGuard(publishedOutputs, new SeparateFilePublicationGuard(localSources, host));

        // The item's own file is also checked for being replaced while it runs.
        string[] ScopedAndOwn(string inputPath) {
            string own = OfficeStorageIdentity.Normalize(inputPath);
            return scopedLocations.Contains(own) ? scopedSources : scopedSources.Append(own).ToArray();
        }
    }

    private static OfficeOcrSessionRequest SnapshotOcrSessionItem(OfficeOcrSessionRequest item) {
        if (item.Pdf is { } pdf) return new(item.Id, new PdfSearchableWorkflowRequest {
            Id = pdf.Id, InputPath = pdf.InputPath, InputStream = pdf.InputStream, OutputPath = pdf.OutputPath,
            OutputStream = pdf.OutputStream, FileConflict = pdf.FileConflict, PublicationGuard = pdf.PublicationGuard,
            Limits = pdf.Limits.CloneAndValidate(), PdfPassword = pdf.PdfPassword, Ocr = pdf.Ocr.Clone(), ReviewAsync = pdf.ReviewAsync, ReviewCorrectionsAsync = pdf.ReviewCorrectionsAsync
        });
        var image = item.Image!;
        return new(item.Id, new ImageOcrWorkflowRequest {
            InputPath = image.InputPath, InputStream = image.InputStream, OutputPath = image.OutputPath,
            OutputStream = image.OutputStream, FileConflict = image.FileConflict, PublicationGuard = image.PublicationGuard,
            Limits = image.Limits.CloneAndValidate(), Ocr = image.Ocr.Clone(), ReviewAsync = image.ReviewAsync
        });
    }
}
