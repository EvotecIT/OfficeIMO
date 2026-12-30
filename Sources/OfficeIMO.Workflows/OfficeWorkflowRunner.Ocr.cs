using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    /// <summary>Recognizes an immutable source snapshot, reopens the generated PDF, and publishes after source and host checks.</summary>
    /// <remarks>The caller owns the OCR engine lifetime. Local inputs are fingerprinted and checked for physical replacement;
    /// provider inputs are reopened before publication. Provider outputs require an explicit direct-write contract.</remarks>
    public async Task<PdfSearchableWorkflowResult> MakePdfSearchableAsync(PdfSearchableWorkflowRequest request,
        IOcrEngine engine, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        ArgumentNullException.ThrowIfNull(engine);
        var diagnostics = new List<OfficeDiagnostic>();
        var inputs = new WorkflowInputSnapshots();
        string? stagingPath = null;
        string? providerDirectory = null;
        int words = 0;
        IReadOnlyList<int> pages = Array.Empty<int>();
        string? providerName = null;
        try {
            if ((request.Id == null || string.IsNullOrWhiteSpace(request.Id))) throw new ArgumentException("Request id cannot be empty.");
            if (!OfficeRuntimeCompatibility.IsDefined(request.FileConflict)) throw new ArgumentException("Choose a supported output conflict policy.");
            var policy = request.FileConflict;
            var limits = request.Limits.CloneAndValidate();
            var options = request.Ocr.Clone();
            options.Validate();
            var selector = request.PageSelector;
            if (selector is not null && options.ReadOptions.PageSelector is not null)
                throw new ArgumentException("Choose a page selector or an absolute OCR selection, not both.");
            var reviewCallback = request.ReviewAsync;
            var correctionCallback = request.ReviewCorrectionsAsync;
            if (reviewCallback is not null && correctionCallback is not null)
                throw new ArgumentException("Choose one OCR review callback.");
            var password = request.PdfPassword;
            var stagingGuard = request.PublicationGuard as IOfficeStagingGuard;
            var inputStream = request.InputStream;
            var outputStream = request.OutputStream;
            string input = ValidateInputLocation(request.InputPath, inputStream);
            string output = outputStream is null ? ValidateLocalOutput(request.OutputPath) : OfficeStorageIdentity.Normalize(request.OutputPath);
            EnsurePdfExtension(inputStream?.Name ?? input);
            EnsurePdfExtension(outputStream?.Name ?? output);
            if (outputStream is not null && policy != OfficeFileConflictPolicy.Replace)
                throw new ArgumentException("A provider output requires the Replace policy after direct-write confirmation.");
            if (string.Equals(input, output, StringComparison.Ordinal)) throw new IOException("Choose an output different from the source PDF.");
            if (inputStream is null) {
                inputStream = new OfficeWorkflowStreamInput(Path.GetFileName(input), token => {
                    token.ThrowIfCancellationRequested();
                    return Task.FromResult<Stream>(new FileStream(input, FileMode.Open, FileAccess.Read, FileShare.Read,
                        81920, FileOptions.Asynchronous | FileOptions.SequentialScan));
                });
            }
            string snapshot = await inputs.CaptureOneAsync(input, inputStream, limits.MaxInputBytes, cancellationToken).ConfigureAwait(false);
            IOfficePublicationGuard? guard = inputs.Guard(request.PublicationGuard, limits.MaxInputBytes, [input], outputStream);
            var loadOptions = CreatePdfLoadOptions(password, limits.MaxInputBytes);
            PdfDocument source = await PdfDocument.LoadAsync(snapshot, loadOptions, cancellationToken).ConfigureAwait(false);
            if (selector is not null)
                options.ReadOptions = ResolveOcrReadSelection(options.ReadOptions, selector, source.Inspect(loadOptions, cancellationToken).PageCount, options.MaxPages);
            options.SourceName ??= inputStream!.Name;
            PdfSearchableOcrReview review;
            try {
                review = await source.PrepareSearchableOcrAsync(engine, options, cancellationToken).ConfigureAwait(false);
            } catch (PdfOcrIncompleteException incomplete) when (incomplete.SearchableReview != null) {
                // The recognized pages are worth saving. Each missing one is named, and the summary asks for a review.
                review = incomplete.SearchableReview;
                foreach (var failed in incomplete.FailedPages.OrderBy(static page => page.Key))
                    diagnostics.Add(WorkflowDiagnostics.Create("OcrPageFailed", $"Page {failed.Key} was not recognized: {failed.Value.Message}",
                        OfficeDiagnosticSeverity.Warning, "recognize",
                        new Dictionary<string, string> { ["page"] = failed.Key.ToString(System.Globalization.CultureInfo.InvariantCulture) }));
            }
            foreach (var page in review.Ocr.Pages) {
                foreach (var diagnostic in page.ProviderDiagnostics) {
                    diagnostics.Add(WorkflowDiagnostics.Create((diagnostic.Code == null || string.IsNullOrWhiteSpace(diagnostic.Code)) ? "OcrProviderDiagnostic" : diagnostic.Code,
                        (diagnostic.Message == null || string.IsNullOrWhiteSpace(diagnostic.Message)) ? "The OCR provider reported a recognition condition." : diagnostic.Message,
                        diagnostic.Severity switch {
                            OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                            OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                            _ => OfficeDiagnosticSeverity.Information
                        },
                        "recognize", new Dictionary<string, string> {
                            ["page"] = page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                            ["providerSeverity"] = diagnostic.Severity.ToString(), ["recoverable"] = diagnostic.IsRecoverable.ToString()
                        }));
                }
                var providerMessages = page.ProviderDiagnostics.Select(item => (item.Code == null || string.IsNullOrWhiteSpace(item.Code)) ? item.Message : item.Code + ": " + item.Message).ToHashSet();
                foreach (string message in page.Diagnostics.Where(item => !(item == null || string.IsNullOrWhiteSpace(item)) && !providerMessages.Contains(item)))
                    diagnostics.Add(WorkflowDiagnostics.Create("OcrPageDiagnostic", message, OfficeDiagnosticSeverity.Warning, "recognize",
                        new Dictionary<string, string> { ["page"] = page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) }));
            }
            if (review.Ocr.AcceptedWordCount == 0 && (review.Ocr.NativeDocument.Text == null || string.IsNullOrWhiteSpace(review.Ocr.NativeDocument.Text)))
                throw new InvalidOperationException("OCR returned no eligible searchable words and the source has no native text.");
            IReadOnlyDictionary<PdfRecognizedWord, string>? corrections = correctionCallback is null ? null
                : await correctionCallback(review, cancellationToken).WaitAsync(cancellationToken).ConfigureAwait(false)
                    ?? throw new InvalidOperationException("OCR review did not return corrected words.");
            IReadOnlyList<PdfRecognizedWord>? selected = reviewCallback is null ? null
                : await reviewCallback(review, cancellationToken).WaitAsync(cancellationToken).ConfigureAwait(false)
                    ?? throw new InvalidOperationException("OCR review did not return a word selection.");
            cancellationToken.ThrowIfCancellationRequested();
            PdfSearchableOcrResult recognized = correctionCallback is not null ? review.ApplyCorrections(corrections!, cancellationToken)
                : reviewCallback is null ? review.ApplyAll(cancellationToken) : review.Apply(selected!, cancellationToken);
            words = recognized.AddedWordCount;
            pages = recognized.ModifiedPages;
            providerName = recognized.Ocr.Pages.Select(page => page.Provider).FirstOrDefault(value => !(value == null || string.IsNullOrWhiteSpace(value)));
            string directory = outputStream is null ? Path.GetDirectoryName(output)!
                : providerDirectory = OfficeTemporaryDirectory.Create("officeimo-ocr-output-");
            if (outputStream is null && stagingGuard is not null)
                await stagingGuard.EnsureStagingDirectoryAllowedAsync(directory, cancellationToken).ConfigureAwait(false);
            Directory.CreateDirectory(directory);
            if (outputStream is null && stagingGuard is not null)
                await stagingGuard.EnsureStagingDirectoryAllowedAsync(directory, cancellationToken).ConfigureAwait(false);
            stagingPath = Path.Combine(directory, ".ocr-" + Guid.NewGuid().ToString("N") + ".tmp");
            using (var file = new FileStream(stagingPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, 81920, FileOptions.Asynchronous))
            using (var bounded = new OfficeWorkflowBoundedWriteStream(file, limits.MaxOutputBytes, leaveOpen: false)) {
                await recognized.Document.SaveAsync(bounded, new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }, cancellationToken).ConfigureAwait(false);
            }
            var outputLoadOptions = CreatePdfLoadOptions(password, limits.MaxOutputBytes);
            PdfDocument reopened = await PdfDocument.LoadAsync(stagingPath, outputLoadOptions, cancellationToken).ConfigureAwait(false);
            if (reopened.Inspect(outputLoadOptions, cancellationToken).PageCount != source.Inspect(loadOptions, cancellationToken).PageCount)
                throw new InvalidDataException("The searchable PDF did not preserve the source page count.");
            diagnostics.Add(WorkflowDiagnostics.Create("SearchablePdfReopened", "The staged searchable PDF was reopened and its page count verified.", stage: "validate-output"));
            long outputBytes = new FileInfo(stagingPath).Length;
            inputs.Dispose();
            if (outputStream is not null) {
                var outcome = await PublishProviderArtifactAsync(stagingPath, output, outputStream, limits.MaxOutputBytes, guard, () => {
                    File.Delete(stagingPath);
                    stagingPath = null;
                    Directory.Delete(providerDirectory!, recursive: false);
                    providerDirectory = null;
                }, diagnostics, cancellationToken).ConfigureAwait(false);
                return new PdfSearchableWorkflowResult(outcome.Status, outcome.Status == OfficeWorkflowStatus.Completed ? outcome.PublishedLocation : null,
                    outcome.Status == OfficeWorkflowStatus.Completed ? PdfOcrPublicationSummary(words, diagnostics) : outcome.Summary, words, pages, providerName, diagnostics, outcome.Recovery,
                    outcome.Status == OfficeWorkflowStatus.Completed ? outcome.OutputBytes : 0);
            }
            string published = await PublishAsync(stagingPath, output, policy, guard, cancellationToken).ConfigureAwait(false);
            stagingPath = null;
            return new PdfSearchableWorkflowResult(OfficeWorkflowStatus.Completed, published, PdfOcrPublicationSummary(words, diagnostics), words, pages, providerName, diagnostics,
                outputBytes: outputBytes);
        } catch (OperationCanceledException error) when (cancellationToken.IsCancellationRequested) {
            ReportInputStagingCleanupFailure(error, diagnostics);
            inputs.Cleanup(diagnostics);
            return new PdfSearchableWorkflowResult(OfficeWorkflowStatus.Canceled, null, "OCR cancelled before publication.", words, pages, providerName, diagnostics);
        } catch (Exception error) when (error is not OutOfMemoryException and not StackOverflowException) {
            ReportInputStagingCleanupFailure(error, diagnostics);
            inputs.Cleanup(diagnostics);
            diagnostics.Add(WorkflowDiagnostics.Create("SearchablePdfFailed", error.Message, OfficeDiagnosticSeverity.Error));
            return new PdfSearchableWorkflowResult(OfficeWorkflowStatus.Failed, null, error.Message, words, pages, providerName, diagnostics);
        } finally {
            inputs.Cleanup(diagnostics);
            if (stagingPath is not null) TryDelete(stagingPath);
            if (providerDirectory is not null) TryDeleteDirectory(providerDirectory);
        }
    }

    private static string PdfOcrPublicationSummary(int words, IReadOnlyList<OfficeDiagnostic> diagnostics) =>
        words == 0 ? "PDF saved; no OCR text was added." : diagnostics.Any(item => item.Severity == OfficeDiagnosticSeverity.Warning)
            ? "Searchable PDF created with recognition warnings; review the diagnostics." : "Searchable PDF created.";

    private static PdfLoadOptions ResolveOcrReadSelection(PdfLoadOptions snapshot, OfficePageSelector selector, int pageCount, int maximumPages) => new() {
        Profile = snapshot.Profile,
        PageSelector = OfficePageSelector.From(selector.Resolve(pageCount, maximumPages, "workflow", "MaxPages").ToArray()),
        LayoutOptions = snapshot.LayoutOptions,
        Pipeline = snapshot.Pipeline
    };
}
