using OfficeIMO.Epub;
using OfficeIMO.Tool.Commands.Reader;
using OfficeIMO.Tool.Commands.Convert;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    // Runs one catalog route through the shared Workflows runner, the same registration the CLI and Workflows hosts use.
    private async Task<AgentConvertResult> ConvertRouteAsync(string path, string outputPath, string format, bool overwrite,
        long maximumInputBytes, long maximumOutputBytes, OfficeConversionProfile outputProfile, CancellationToken token,
        PdfEpubLayout? epubLayout = null, bool ocr = false, string? ocrLanguage = null, string? ocrPages = null,
        EpubReaderProfile? epubProfile = null, bool epubGrayscale = false, OfficeIMO.Project.ProjectFileFormat? generation = null, string? projectCurrencyCode = null) {
        string input = _pathPolicy.ResolveInput(path);
        if (Directory.Exists(input)) throw new AgentUsageException("Document conversion requires one local file; directory packages are limited to iWork sources.");
        string destination = _pathPolicy.ResolveOutput(outputPath);
        ReaderToolPathSafety.EnsureDistinctFile(input, destination);
        string target = "." + format;
        if (!Path.GetExtension(destination).Equals(target, StringComparison.OrdinalIgnoreCase))
            throw new AgentUsageException("The output path extension must match the requested conversion format.");
        var runner = new OfficeWorkflowRunner();
        string extension = OfficeConversionCapabilityCatalog.GetSourceExtension(input).ToLowerInvariant();
        OfficeWorkflowRoute route = (extension.Length == 0 ? null : OfficeWorkflowCatalog.Find(extension, target, runner.ConversionRoutes))
            ?? throw new AgentUsageException("No conversion route converts '" + extension + "' to '" + target
                + "'. Use officeimo_capabilities with operation 'convert' to list the supported routes.");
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
            InputPath = input, OutputPath = destination, Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = route.Id, OutputProfile = outputProfile,
            ConversionOptions = epub != null || epubProfile.HasValue || epubGrayscale || generation.HasValue || projectCurrencyCode != null ? new OfficeConversionOptions {
                EpubSave = epubProfile.HasValue || epubGrayscale
                    ? new EpubSaveOptions { ReaderProfile = epubProfile ?? EpubReaderProfile.Standard, GrayscaleImages = epubGrayscale } : null,
                RouteOptions = epub != null || generation.HasValue || projectCurrencyCode != null ? new OfficeWorkflowRouteOptions { PdfEpub = epub, ProjectFormat = generation, ProjectCurrencyCode = projectCurrencyCode } : null
            } : null,
            FileConflict = overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail,
            Limits = new OfficeOperationLimits { MaximumInputBytes = maximumInputBytes, MaximumOutputBytes = maximumOutputBytes },
            PublicationGuard = new AgentConversionPublicationGuard(_pathPolicy, input)
        };
        OfficeWorkflowResult workflow = await runner.RunAsync(request, cancellationToken: token).ConfigureAwait(false);
        return new AgentConvertResult {
            SourcePath = input, OutputPath = workflow.OutputPath ?? string.Empty, Format = format,
            LengthBytes = workflow.OutputBytes, Sha256 = workflow.OutputSha256 ?? string.Empty,
            DiagnosticCount = workflow.Diagnostics.Count, Workflow = workflow
        };
    }
}
