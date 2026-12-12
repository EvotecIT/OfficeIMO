using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static (byte[] Bytes, OfficeWorkflowConversionEvidence Evidence) ConvertTier1(ValidatedRequest request,
        byte[] input, CancellationToken token, bool emitHtmlTaggedStructure,
        IReadOnlyDictionary<string, byte[]>? htmlResourceSnapshots) {
        using var source = new MemoryStream(input, false);
        using var output = new OfficeWorkflowBoundedMemoryStream(request.Limits.MaximumOutputBytes);
        var evidence = ConvertTier1(request, source, output, token, emitHtmlTaggedStructure, htmlResourceSnapshots);
        return (output.ToArray(), evidence);
    }

    private static OfficeWorkflowConversionEvidence ConvertTier1(ValidatedRequest request,
        Stream source, Stream output, CancellationToken token, bool emitHtmlTaggedStructure = true,
        IReadOnlyDictionary<string, byte[]>? htmlResourceSnapshots = null) {
        OfficeWorkflow.RegisterConversions();
        OfficeConversionOptions options = request.UnifiedConversionOptions?.Clone() ?? new();
        options.RouteId = request.Route!.Id;
        options.SourceName = request.InputStream is { } provider &&
            (OfficeWorkflow.IsPublicationEpubRoute(request.Route.Id) || OfficeWorkflow.IsImportedEbookRoute(request.Route.Id) ||
             request.Route.Id == "ebook-fb2-docx")
            ? provider.Name : Path.GetFileName(request.InputPath);
        options.TargetName = options.EpubReaderProfile == OfficeIMO.Epub.EpubReaderProfile.Kobo
            ? Path.GetFileName(request.OutputStream?.Name ?? request.OutputPath) : "output" + request.Route.TargetExtension;
        options.MaximumInputBytes = request.Limits.MaximumInputBytes;
        options.MaximumOutputBytes = request.Limits.MaximumOutputBytes;
        options.MaximumXmlCharactersInPart = request.Limits.MaximumXmlCharactersInPart;
        options.OutputProfile = request.OutputProfile;
        options.PdfLoad = (options.PdfLoad ?? request.PdfLoadOptions).Clone(request.Limits.MaximumInputBytes,
            options.PdfLoad?.Password ?? request.PdfLoadOptions.Password);
        if (!emitHtmlTaggedStructure) {
            options.Html ??= new HtmlPdfExportOptions();
            options.Html.PdfOptions.TaggedStructureMode(PdfTaggedStructureMode.None);
        }
        options.ResourceDirectory = Path.GetDirectoryName(Path.GetFullPath(request.InputPath));
        options.ResourceSnapshots = htmlResourceSnapshots ?? (request.InputStream == null ? null : new Dictionary<string, byte[]>());
        try {
            OfficeConversionReport report = OfficeConverter.ConvertAsync(source, OfficeConverter.FormatForExtension(Path.GetExtension(options.SourceName)),
                output, OfficeConverter.FormatForExtension(request.Route.TargetExtension), options, token).GetAwaiter().GetResult();
            return new OfficeWorkflowConversionEvidence(report);
        } catch (OfficeConversionException error) {
            throw new WorkflowConversionFailureException(error, new OfficeWorkflowConversionEvidence(error.Report), importDiagnosticSources: new HashSet<string>(new[] { "Word", "Excel", "PowerPoint" }));
        }
    }
}
