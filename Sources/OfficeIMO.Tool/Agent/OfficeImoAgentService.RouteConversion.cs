using OfficeIMO.Epub;
using OfficeIMO.Tool.Commands.Reader;
using OfficeIMO.Tool.Commands.Convert;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    // The output extension and the format always agree. JSON means the data of a data file and the Reader result of
    // any other document, the same as the convert command; "reader-json" asks for the Reader result of a data file.
    private static string ResolveConversionFormat(string path, string? outputPath, string? format) {
        string extension = Path.GetExtension(outputPath ?? string.Empty).ToLowerInvariant();
        string requested = string.IsNullOrWhiteSpace(format) ? extension.TrimStart('.') : format.Trim().TrimStart('.').ToLowerInvariant();
        if (requested.Length == 0) {
            throw new AgentUsageException(string.IsNullOrWhiteSpace(outputPath) ? "An output path is required."
                : "The output path has no extension. Add one, such as .pdf or .md, or pass a format.");
        }
        if (requested == "md") requested = "markdown";
        if (!string.IsNullOrWhiteSpace(outputPath)) {
            bool matches = requested switch {
                "markdown" => extension is ".md" or ".markdown",
                "reader-json" => extension == ".json",
                _ => extension == "." + requested
            };
            if (!matches) {
                throw new AgentUsageException("The output path extension '" + extension + "' does not match the format '" + requested
                    + "'. Change one of them, or leave the format out to use the extension.");
            }
        }
        if (requested != "json") return requested;
        string source = OfficeConversionCapabilityCatalog.GetSourceExtension(path).ToLowerInvariant();
        return source.Length > 0 && ConvertRoutes.FindData(source, ".json") != null ? requested : "reader-json";
    }

    // Structured-data routes run in OfficeConverter, as they do for the convert command.
    private async Task<AgentConvertResult> ConvertDataAsync(string input, string destination, string format, string routeId,
        bool overwrite, long maxInputBytes, long maxOutputBytes, System.Globalization.CultureInfo? culture, CancellationToken token) {
        if (!overwrite && File.Exists(destination))
            throw new AgentUsageException("Output file already exists. Choose a new path or explicitly enable overwrite.");
        OfficeConversionReport report;
        try {
            report = await OfficeConverter.ConvertFileAsync(input, destination, new OfficeConversionOptions {
                RouteId = routeId, Culture = culture, MaxInputBytes = maxInputBytes, MaxOutputBytes = maxOutputBytes,
                LossPolicy = OfficeLossPolicy.Report,
                FileConflict = overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail,
                PublicationGuard = new AgentConversionPublicationGuard(_pathPolicy, input)
            }, ConversionInput(input), token).ConfigureAwait(false);
        } catch (ArgumentException error) when (error.ParamName == nameof(OfficeOutputOptions.Culture)) {
            throw new AgentUsageException(error.Message, error);
        } catch (Exception error) when (error is OfficeConversionException or InvalidDataException or IOException) {
            throw new AgentUsageException("The data could not be converted: " + AgentJson.Limit(error.Message, 480), error);
        }
        string sha256;
        long length;
        using (FileStream written = File.OpenRead(destination)) {
            length = written.Length;
            sha256 = System.Convert.ToHexString(await System.Security.Cryptography.SHA256.HashDataAsync(written, token).ConfigureAwait(false)).ToLowerInvariant();
        }
        return new AgentConvertResult {
            SourcePath = input, OutputPath = destination, Format = format, LengthBytes = length, Sha256 = sha256,
            DiagnosticCount = report.Diagnostics.Count,
            Diagnostics = report.Diagnostics.Count == 0 ? null : report.Diagnostics.Take(8).Select(diagnostic => new AgentDiagnosticSummary {
                Code = AgentJson.Limit(diagnostic.Code, 96), Severity = diagnostic.Severity.ToString(), Message = AgentJson.Limit(diagnostic.Message, 256)
            }).ToArray()
        };
    }

    private OfficeConversionExecutionInput ConversionInput(string path) =>
        new(Path.GetFileName(path), _ => Task.FromResult<Stream>(_pathPolicy.OpenFile(path)), ExpectedSha256: null);

    // Runs one catalog route through the shared Workflows runner, the same registration the CLI and Workflows hosts use.
    private async Task<AgentConvertResult> ConvertRouteAsync(string path, string outputPath, string format, bool overwrite,
        long maxInputBytes, long maxOutputBytes, OfficeConversionProfile outputProfile, CancellationToken token,
        PdfEpubLayout? epubLayout = null, bool ocr = false, string? ocrLanguage = null, string? ocrPages = null,
        EpubReaderProfile? epubProfile = null, bool epubGrayscale = false, OfficeIMO.Project.ProjectFileFormat? generation = null, string? projectCurrencyCode = null,
        System.Globalization.CultureInfo? culture = null) {
        string input = _pathPolicy.ResolveInput(path);
        if (Directory.Exists(input)) throw new AgentUsageException("Document conversion requires one local file; directory packages are limited to iWork sources.");
        string destination = _pathPolicy.ResolveOutput(outputPath);
        ReaderToolPathSafety.EnsureDistinctFile(input, destination);
        string target = "." + format;
        if (!Path.GetExtension(destination).Equals(target, StringComparison.OrdinalIgnoreCase))
            throw new AgentUsageException("The output path extension must match the requested conversion format.");
        var runner = new OfficeWorkflowRunner();
        string extension = OfficeConversionCapabilityCatalog.GetSourceExtension(input).ToLowerInvariant();
        OfficeWorkflowRoute? found = extension.Length == 0 ? null : OfficeWorkflowCatalog.Find(extension, target, runner.ConversionRoutes);
        if (found == null && extension.Length > 0 && ConvertRoutes.FindData(extension, target) is { } data) {
            RequireDefaultOutputProfile(outputProfile);
            return await ConvertDataAsync(input, destination, format, data.Id, overwrite, maxInputBytes, maxOutputBytes, culture, token).ConfigureAwait(false);
        }
        OfficeWorkflowRoute route = found
            ?? throw new AgentUsageException("No conversion route converts '" + extension + "' to '" + target
                + "'. Use officeimo_list_capabilities with operation 'convert' to list the supported routes.");
        PdfEpubOptions? epub = epubLayout is { } layout ? new PdfEpubOptions { Layout = layout } : null;
        if (ocr) {
            try {
                epub = PdfEpubOcr.CreateOptions(_pdfOcrCatalog, _pdfOcrProviderOptions, epubLayout, ocrLanguage, ocrPages);
            } catch (KeyNotFoundException) {
                throw new AgentUsageException("PDF EPUB OCR requires the optional OfficeIMO.Ocr.Tesseract provider. Start the server with --ocr-provider-assembly.");
            } catch (Exception error) when (error is FileNotFoundException or ArgumentException) {
                throw new AgentUsageException(error.Message);
            }
        }
        var request = new OfficeWorkflowRequest {
            InputPath = input, OpenLocalInput = _pathPolicy.OpenFile, OutputPath = destination, Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = route.Id, OutputProfile = outputProfile,
            ConversionOptions = epub != null || epubProfile.HasValue || epubGrayscale || generation.HasValue || projectCurrencyCode != null || culture != null ? new OfficeConversionOptions {
                Culture = culture,
                EpubSave = epubProfile.HasValue || epubGrayscale
                    ? new EpubSaveOptions { ReaderProfile = epubProfile ?? EpubReaderProfile.Standard, GrayscaleImages = epubGrayscale } : null,
                RouteOptions = epub != null || generation.HasValue || projectCurrencyCode != null ? new OfficeWorkflowRouteOptions { PdfEpub = epub, ProjectFormat = generation, ProjectCurrencyCode = projectCurrencyCode } : null
            } : null,
            FileConflict = overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail,
            Limits = new OfficeOperationLimits { MaxInputBytes = maxInputBytes, MaxOutputBytes = maxOutputBytes },
            PublicationGuard = new AgentConversionPublicationGuard(_pathPolicy, input)
        };
        OfficeWorkflowResult workflow = await runner.RunAsync(request, cancellationToken: token).ConfigureAwait(false);
        if (workflow.Failure is { } failure && WorkflowFailureText.Describe(failure) is { } reason) workflow = workflow.WithFailureMessage(reason);
        return new AgentConvertResult {
            SourcePath = input, OutputPath = workflow.OutputPath ?? string.Empty, Format = format,
            LengthBytes = workflow.OutputBytes, Sha256 = workflow.OutputSha256 ?? string.Empty,
            DiagnosticCount = workflow.Diagnostics.Count, Workflow = workflow
        };
    }
}
