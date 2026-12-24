using System.Diagnostics;
using OfficeIMO.Drawing;
using OfficeIMO.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner : IOfficeOutputWorkflowRunner {
    /// <inheritdoc />
    public async Task<PdfPageImageExportResult> ExportPdfPagesAsync(
        PdfPageImageExportRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        var stopwatch = Stopwatch.StartNew();
        var diagnostics = new List<OfficeDiagnostic>();
        string? stagingDirectory = null;
        long inputBytes = 0L;
        WorkflowFailureStage failureStage = WorkflowFailureStage.Validation;
        ValidatedImageExportRequest? validated = null;
        var inputs = new WorkflowInputSnapshots();
        var stagingGuard = request.PublicationGuard as IOfficeStagingGuard;

        try {
            validated = ValidateImageExportRequest(request);
            failureStage = WorkflowFailureStage.Input;
            validated = await inputs.CaptureAsync(validated, cancellationToken).ConfigureAwait(false);
            inputBytes = new FileInfo(validated.InputPath).Length;
            EnforceInputLimit(validated.InputPath, inputBytes, validated.Limits);
            Report(progress, validated.Id, "validate", "Validating PDF and page selection", 0.05D);
            cancellationToken.ThrowIfCancellationRequested();

            PdfDocument document = await PdfDocument
                .LoadAsync(validated.InputPath, validated.LoadOptions, cancellationToken)
                .ConfigureAwait(false);
            PdfDocumentInfo info = document.Inspect(validated.LoadOptions, cancellationToken);
            int[] pageNumbers = ResolvePageNumbers(validated.PageSelector, info.PageCount, validated.MaxPages);

            string parent = validated.DirectoryOutput is null ? Path.GetDirectoryName(validated.OutputDirectory)! : Path.GetTempPath();
            failureStage = WorkflowFailureStage.Output;
            if (validated.DirectoryOutput is null && stagingGuard is not null)
                await stagingGuard.EnsureStagingDirectoryAllowedAsync(parent, cancellationToken).ConfigureAwait(false);
            Directory.CreateDirectory(parent);
            if (validated.DirectoryOutput is null && stagingGuard is not null)
                await stagingGuard.EnsureStagingDirectoryAllowedAsync(parent, cancellationToken).ConfigureAwait(false);
            stagingDirectory = validated.DirectoryOutput is null
                ? Path.Combine(parent, ".officeimo-images." + Guid.NewGuid().ToString("N") + ".tmp")
                : OfficeIMO.Core.Internal.OfficeTemporaryDirectory.Create("officeimo-images-");
            failureStage = WorkflowFailureStage.Operation;

            var options = new PdfImageExportOptions {
                Scale = validated.Scale,
                Format = validated.Format,
                PageSelector = OfficePageSelector.Parse(OfficePageSelector.From(pageNumbers).ToString()),
                RasterEncoding = validated.RasterEncoding,
                MaxOutputWidth = validated.MaxDimension,
                MaxOutputHeight = validated.MaxDimension,
                MaxOutputs = validated.MaxPages,
                MaxOutputBytes = validated.Limits.MaxOutputBytes
            };
            var exportProgress = new InlineProgress<OfficeProgress>(item => {
                double fraction = pageNumbers.Length == 0 ? 0D : (double)item.CompletedCount / pageNumbers.Length;
                Report(progress, validated.Id, "render", "Rendering selected PDF pages", 0.12D + fraction * 0.58D);
            });
            options.Progress = exportProgress;

            Report(progress, validated.Id, "render", "Rendering selected PDF pages", 0.12D);
            OfficeImageExportBatchSaveResult saved;
            try {
                saved = await document.SaveImageFilesAsync(stagingDirectory, options, cancellationToken)
                    .ConfigureAwait(false);
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException && !OfficeIMO.Core.Internal.OfficeContentLimit.Is(exception)
                // A damaged page or a reading limit is about the input, not the output.
                && !OfficeIMO.Core.Internal.OfficeInputFailure.Is(exception)
                && (exception is not OfficeLimitExceededException || OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception))) {
                failureStage = WorkflowFailureStage.Output;
                throw;
            }
            cancellationToken.ThrowIfCancellationRequested();
            long outputBytes = 0L;
            Report(progress, validated.Id, "validate-output", "Validating page image output", 0.74D);
            for (int index = 0; index < saved.Files.Count; index++) {
                OfficeImageExportSavedFile file = saved.Files[index];
                outputBytes = checked(outputBytes + file.Length);
                byte[] bytes = await OfficeRuntimeCompatibility.ReadAllBytesAsync(file.Path, cancellationToken).ConfigureAwait(false);
                if (!OfficeImageReader.TryValidateContent(bytes, file.Path, out OfficeImageInfo imageInfo, cancellationToken) ||
                    imageInfo.Width != file.Width || imageInfo.Height != file.Height) {
                    throw new InvalidOperationException("A staged page image failed content and dimension validation.");
                }
                AddImageDiagnostics(file.Diagnostics, diagnostics, pageNumbers[index]);
            }
            if (outputBytes > validated.Limits.MaxOutputBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", validated.Limits.MaxOutputBytes, message: $"Generated images total {outputBytes:N0} bytes, above the configured {validated.Limits.MaxOutputBytes:N0}-byte limit.");
            }

            diagnostics.Add(WorkflowDiagnostics.Create(
                "PageImagesReopened",
                "Every staged page image was decoded and its dimensions were verified before publication.",
                stage: "validate-output",
                details: new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["pageCount"] = saved.Files.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["format"] = validated.Format.ToString(),
                    ["outputBytes"] = outputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture)
                }));
            failureStage = WorkflowFailureStage.Output;
            Report(progress, validated.Id, "publish", "Publishing the validated image folder", 0.9D);
            inputs.Dispose();
            cancellationToken.ThrowIfCancellationRequested();
            if (validated.DirectoryOutput is not null) {
                return await PublishProviderImagesAsync(validated, saved, pageNumbers, inputBytes, stopwatch,
                    diagnostics, cancellationToken).ConfigureAwait(false);
            }
            string publishedDirectory = await PublishDirectoryAsync(
                    stagingDirectory,
                    validated.OutputDirectory,
                    validated.FileConflict,
                    diagnostics,
                    cancellationToken,
                    validated.PublicationGuard)
                .ConfigureAwait(false);
            stagingDirectory = null;

            var files = new List<PdfPageImageFile>(saved.Files.Count);
            for (int index = 0; index < saved.Files.Count; index++) {
                OfficeImageExportSavedFile file = saved.Files[index];
                files.Add(new PdfPageImageFile(
                    pageNumbers[index],
                    Path.Combine(publishedDirectory, Path.GetFileName(file.Path)),
                    file.Format,
                    file.Width,
                    file.Height,
                    file.Length));
            }
            Report(progress, validated.Id, "complete", "Page images are ready", 1D);
            return new PdfPageImageExportResult(
                validated.Id,
                OfficeWorkflowStatus.Completed,
                OfficeWorkflowFailureKind.None,
                publishedDirectory,
                inputBytes,
                outputBytes,
                stopwatch.Elapsed,
                $"Exported {files.Count:N0} PDF {(files.Count == 1 ? "page" : "pages")} as {validated.Format}.",
                files,
                diagnostics);
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            diagnostics.Add(WorkflowDiagnostics.Create(
                "Cancelled",
                "Page export was cancelled before publication.",
                OfficeDiagnosticSeverity.Information,
                "cancel"));
            return new PdfPageImageExportResult(
                validated?.Id ?? request.Id,
                OfficeWorkflowStatus.Canceled,
                OfficeWorkflowFailureKind.None,
                null,
                inputBytes,
                0L,
                stopwatch.Elapsed,
                "Cancelled",
                Array.Empty<PdfPageImageFile>(),
                diagnostics);
        } catch (Exception ex) when (ex is not OutOfMemoryException and not StackOverflowException) {
            ReportInputStagingCleanupFailure(ex, diagnostics);
            IReadOnlyDictionary<string, string> details = CreateFailureDetails(ex);
            string message = WorkflowFailureText.Permission(ex) ?? ex.Message;
            diagnostics.Add(WorkflowDiagnostics.Create(
                "PageImageExportFailed",
                message,
                OfficeDiagnosticSeverity.Error,
                GetDiagnosticStage(failureStage),
                details));
            return new PdfPageImageExportResult(
                validated?.Id ?? request.Id,
                OfficeWorkflowStatus.Failed,
                ClassifyFailure(ex, failureStage),
                null,
                inputBytes,
                0L,
                stopwatch.Elapsed,
                "Page image export failed: " + message,
                Array.Empty<PdfPageImageFile>(),
                diagnostics) { Failure = ex };
        } finally {
            inputs.Cleanup(diagnostics);
            if (stagingDirectory is not null) TryDeleteDirectory(stagingDirectory);
        }
    }

    private static ValidatedImageExportRequest ValidateImageExportRequest(PdfPageImageExportRequest request) {
        if ((request.Id == null || string.IsNullOrWhiteSpace(request.Id))) throw new ArgumentException("Request id cannot be empty.", nameof(request));
        if ((request.InputPath == null || string.IsNullOrWhiteSpace(request.InputPath))) throw new ArgumentException("Input path cannot be empty.", nameof(request));
        if ((request.OutputDirectory == null || string.IsNullOrWhiteSpace(request.OutputDirectory))) throw new ArgumentException("Output directory cannot be empty.", nameof(request));
        string inputPath = ValidateInputLocation(request.InputPath, request.InputStream);
        EnsurePdfExtension(request.InputStream?.Name ?? inputPath);
        string outputDirectory = request.DirectoryOutput is null
            ? OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(ValidateLocalOutput(request.OutputDirectory))
            : OfficeStorageIdentity.Normalize(request.OutputDirectory);
        if (request.DirectoryOutput is not null && request.FileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentException("Provider folder publication requires explicit Replace semantics.", nameof(request));
        if (request.DirectoryOutput is null && string.IsNullOrEmpty(Path.GetDirectoryName(outputDirectory))) {
            throw new ArgumentException("Output directory cannot be a filesystem root.", nameof(request));
        }
        if (request.DirectoryOutput is null && request.InputStream is null && OfficeStorageIdentity.GetLocalPath(inputPath) is { } localInput && OfficeWorkflowPathIdentity.IsSameOrDescendant(localInput, outputDirectory)) {
            throw new ArgumentException("Output directory cannot be the source PDF path or one of its physical ancestors.", nameof(request));
        }
        if (!OfficeRuntimeCompatibility.IsDefined(request.Format)) throw new ArgumentOutOfRangeException(nameof(request.Format));
        if (request.Scale <= 0D || double.IsNaN(request.Scale) || double.IsInfinity(request.Scale)) {
            throw new ArgumentOutOfRangeException(nameof(request.Scale));
        }
        if (request.MaxDimension is < 1) throw new ArgumentOutOfRangeException(nameof(request.MaxDimension));
        if (request.MaxPages < 1) throw new ArgumentOutOfRangeException(nameof(request.MaxPages));
        if (!OfficeRuntimeCompatibility.IsDefined(request.FileConflict)) throw new ArgumentOutOfRangeException(nameof(request.FileConflict));
        OfficePageSelector? pageSelector = (request.Pages == null || string.IsNullOrWhiteSpace(request.Pages))
            ? null
            : OfficePageSelector.Parse(request.Pages);
        OfficeOperationLimits limits = (request.Limits ?? throw new ArgumentException("Workflow limits cannot be null.", nameof(request))).CloneAndValidate();
        return new ValidatedImageExportRequest(
            request.Id,
            inputPath,
            outputDirectory,
            pageSelector,
            request.Format,
            (request.RasterEncoding ?? throw new ArgumentException("Raster encoding settings cannot be null.", nameof(request))).Clone(),
            request.Scale,
            request.MaxDimension,
            request.MaxPages,
            request.FileConflict,
            limits,
            CreatePdfLoadOptions(request.PdfPassword, limits.MaxInputBytes),
            request.PublicationGuard, request.InputStream, request.DirectoryOutput);
    }

    private static int[] ResolvePageNumbers(OfficePageSelector? selector, int pageCount, int maximumPages) {
        if (pageCount < 1) throw new InvalidOperationException("The source PDF has no pages.");
        if (selector is not null) return selector.Resolve(pageCount, maximumPages, "workflow", "MaxPages").ToArray();
        if (pageCount > maximumPages) throw new OfficeLimitExceededException("workflow", "MaxPages", maximumPages, message: "Page selection exceeds the configured page limit.");
        return Enumerable.Range(1, pageCount).ToArray();
    }

    private static void AddImageDiagnostics(
        IReadOnlyList<OfficeDiagnostic> source,
        ICollection<OfficeDiagnostic> destination,
        int pageNumber) {
        foreach (OfficeDiagnostic item in source) {
            OfficeDiagnosticSeverity severity = item.Severity switch {
                OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                _ => OfficeDiagnosticSeverity.Information
            };
            destination.Add(WorkflowDiagnostics.Create(
                item.Code,
                item.Message,
                severity,
                "render",
                new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["pageNumber"] = pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture)
                }));
        }
    }

    private sealed record ValidatedImageExportRequest(
        string Id,
        string InputPath,
        string OutputDirectory,
        OfficePageSelector? PageSelector,
        OfficeImageExportFormat Format,
        OfficeRasterEncodingOptions RasterEncoding,
        double Scale,
        int? MaxDimension,
        int MaxPages,
        OfficeFileConflictPolicy FileConflict,
        OfficeOperationLimits Limits,
        PdfLoadOptions LoadOptions,
        IOfficePublicationGuard? PublicationGuard = null,
        OfficeWorkflowStreamInput? InputStream = null,
        OfficeWorkflowDirectoryOutput? DirectoryOutput = null);
}
