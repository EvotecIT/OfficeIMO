using OfficeIMO.Workflows;
using OfficeIMO.Workflows.IWork;
using OfficeIMO.Pdf;

namespace OfficeIMO.Studio.Features.Conversion;

/// <summary>What a file converts to: the route that converts it, the format's name and its file extension.</summary>
internal sealed record ConversionTarget(string Route, string Name, string Extension);

/// <summary>A document format that converts: the extension it is read from, its name, and what it converts to, the most useful first.</summary>
internal sealed record ConversionSource(string Extension, string Name, IReadOnlyList<ConversionTarget> Targets);

/// <summary>
/// A note about a conversion's fidelity in plain words for the person converting, such as content the result shows
/// differently; severity is "warning" or "error" and code is the converter's stable diagnostic code.
/// </summary>
internal sealed record ConversionNote(string Severity, string Message, string Code);

/// <summary>A finished conversion: the route used, the output's size and the converter's notes.</summary>
internal sealed record ConversionResult(string Route, string Source, long OutputBytes, IReadOnlyList<ConversionNote> Notes);

/// <summary>
/// Converts documents through the same workflow routes as OfficeIMO Studio's Convert window, among them Word, Excel,
/// PowerPoint, Pages, Numbers, Keynote, OpenDocument, web, e-book and email files.
/// </summary>
internal static class DocumentConversion {
    private static readonly OfficeWorkflowRunner Runner = IWorkWorkflow.CreateRunner();

    // The formats people ask for most come first, whatever the source.
    private static readonly string[] TargetOrder = [".pdf", ".docx", ".xlsx", ".pptx", ".html", ".md", ".epub", ".csv", ".txt"];

    /// <summary>
    /// The formats that convert, one per file extension. Routes that need an image codec the engine doesn't have are left
    /// out, and so are those between Access formats: they refuse any database with queries, forms or settings the other
    /// format can't hold, which is nearly every database Access made.
    /// </summary>
    internal static IReadOnlyList<ConversionSource> Sources { get; } = CreateSources();

    /// <summary>The format of a file by its extension, or null when it doesn't convert.</summary>
    internal static ConversionSource? SourceFor(string path) {
        string extension = OfficeConversionCapabilityCatalog.GetSourceExtension(path);
        return Sources.FirstOrDefault(source => string.Equals(source.Extension, extension, StringComparison.OrdinalIgnoreCase));
    }

    private static ConversionSource[] CreateSources() {
        OfficeWorkflowRoute[] routes = Runner.ConversionRoutes
            .Where(static route => !route.RequiresImageCodec && route.TargetExtension is not (".mdb" or ".accdb")).ToArray();
        return routes.SelectMany(static route => route.SourceExtensions).Distinct(StringComparer.OrdinalIgnoreCase)
            .Select(extension => {
                OfficeWorkflowRoute[] matching = routes.Where(route => route.SourceExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase)).ToArray();
                ConversionTarget[] targets = RoutesFrom(extension, matching)
                    .Where(route => !string.Equals(route.TargetExtension, extension, StringComparison.OrdinalIgnoreCase))
                    .Select(static route => new ConversionTarget(route.Id, route.Target, route.TargetExtension)).ToArray();
                return new ConversionSource(extension, Named(extension, matching).Source, targets);
            })
            .Where(static source => source.Targets.Count > 0)
            .OrderBy(static source => source.Extension, StringComparer.Ordinal).ToArray();
    }

    /// <summary>One route for each format a file with this extension converts to, the most useful format first.</summary>
    internal static IReadOnlyList<OfficeWorkflowRoute> RoutesFrom(string extension, IEnumerable<OfficeWorkflowRoute> routes) =>
        routes.Where(route => route.SourceExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase))
            .GroupBy(static route => route.TargetExtension, StringComparer.OrdinalIgnoreCase)
            .Select(group => Preferred(extension, group.Key, group.ToArray()))
            .OrderBy(static route => Array.IndexOf(TargetOrder, route.TargetExtension) is var index && index < 0 ? int.MaxValue : index)
            .ThenBy(static route => route.Target, StringComparer.Ordinal).ToArray();

    /// <summary>
    /// The catalog's choice between routes to the same format, or the route whose own extension this is, as text files are
    /// plain text before they are HTML or Markdown.
    /// </summary>
    private static OfficeWorkflowRoute Preferred(string source, string target, OfficeWorkflowRoute[] routes) =>
        OfficeWorkflowCatalog.Find(source, target, routes) ?? Named(source, routes);

    private static OfficeWorkflowRoute Named(string extension, OfficeWorkflowRoute[] routes) =>
        routes.FirstOrDefault(route => string.Equals(route.SourceExtensions[0], extension, StringComparison.OrdinalIgnoreCase)) ?? routes[0];

    /// <summary>
    /// Converts a local file to the format <paramref name="outputPath"/>'s extension names, replacing what is there.
    /// </summary>
    /// <param name="password">The password of a protected document, or null.</param>
    /// <param name="progress">Receives the stage the conversion has reached: validate, execute, validate-output, publish or complete.</param>
    internal static async Task<ConversionResult> ConvertAsync(string inputPath, string outputPath, string? password = null,
        Action<string>? progress = null, CancellationToken cancellationToken = default) {
        if (string.IsNullOrWhiteSpace(inputPath) || !Path.IsPathFullyQualified(inputPath))
            throw new ArgumentException("Give the document to convert as an absolute path.", nameof(inputPath));
        if (string.IsNullOrWhiteSpace(outputPath) || !Path.IsPathFullyQualified(outputPath))
            throw new ArgumentException("Give the converted document an absolute destination.", nameof(outputPath));
        // Pages, Numbers and Keynote documents can be folders.
        if (!File.Exists(inputPath) && !Directory.Exists(inputPath)) throw new FileNotFoundException("The document to convert was not found.", inputPath);
        string name = Path.GetFileName(inputPath);
        string extension = Path.GetExtension(outputPath);
        ConversionTarget target = SourceFor(inputPath)?.Targets.FirstOrDefault(candidate =>
                string.Equals(candidate.Extension, extension, StringComparison.OrdinalIgnoreCase))
            ?? throw new NotSupportedException($"“{name}” is not a format OfficeIMO converts to {extension.TrimStart('.').ToUpperInvariant()}.");
        OfficeWorkflowRoute route = Runner.ConversionRoutes.First(candidate => candidate.Id == target.Route);
        bool fromPdf = route.SourceExtensions.Contains(".pdf", StringComparer.OrdinalIgnoreCase);
        return await RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            InputPath = inputPath,
            OutputPath = outputPath,
            ConversionRouteId = route.Id,
            PdfPassword = fromPdf ? password : null,
            ConversionOptions = password is null || fromPdf ? null : new OfficeConversionOptions { SourcePassword = password },
            FileConflict = OfficeFileConflictPolicy.Replace
        }, route.Source, $"“{name}” couldn’t be converted", progress, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>The formats a PDF converts to, by the route that converts it: Word, Excel, PowerPoint and HTML.</summary>
    internal static IReadOnlyDictionary<string, string> PdfTargets { get; } = new Dictionary<string, string>(StringComparer.Ordinal) {
        ["word"] = "pdf-docx", ["excel"] = "pdf-xlsx", ["powerpoint"] = "pdf-pptx", ["html"] = "pdf-html"
    };

    /// <summary>
    /// Converts a PDF, such as the open revision of a document, to Word, Excel, PowerPoint or HTML at
    /// <paramref name="outputPath"/>, replacing what is there. The read options retain the open document's decoding limits.
    /// </summary>
    internal static async Task<ConversionResult> ConvertPdfAsync(byte[] pdf, PdfLoadOptions? readOptions, string target, string outputPath,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(pdf);
        if (!PdfTargets.TryGetValue(target, out string? routeId) || OfficeWorkflowCatalog.FindExecutable(routeId) is null)
            throw new ArgumentException($"“{target}” isn't a format a PDF converts to.", nameof(target));
        if (string.IsNullOrWhiteSpace(outputPath) || !Path.IsPathFullyQualified(outputPath))
            throw new ArgumentException("Give the converted document an absolute destination.", nameof(outputPath));
        // The runner reads a file; the revision goes to a private temporary folder that is removed afterwards.
        string folder = Directory.CreateTempSubdirectory("officeimo-convert-").FullName;
        try {
            string inputPath = Path.Combine(folder, "document.pdf");
            await File.WriteAllBytesAsync(inputPath, pdf, cancellationToken).ConfigureAwait(false);
            return await RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert,
                InputPath = inputPath,
                OutputPath = outputPath,
                ConversionRouteId = routeId,
                InputPdfLoadOptions = readOptions,
                FileConflict = OfficeFileConflictPolicy.Replace
            }, "PDF", "The PDF couldn’t be converted", progress: null, cancellationToken).ConfigureAwait(false);
        } finally {
            try { Directory.Delete(folder, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    /// <summary>What a route always does, whatever the document holds, so it says nothing about this conversion.</summary>
    private static readonly HashSet<string> RouteStatements = new(StringComparer.Ordinal) {
        "pdf-editable-layout-reconstructed", "pdf-editable-content-reconstructed", "pdf-semantic-layout-reflowed"
    };

    /// <summary>The sentence shown for a diagnostic code. Apps can translate these fixed sentences or the code.</summary>
    private static string PlainNote(string code) => code switch {
        "font-family-substitution" or "FontFamilySubstituted" => "A font wasn’t available, so a similar one was used.",
        "pdf-vector-graphics-reconstructed-semantically" or "pdf-vector-appearance-omitted" or "pdf-vectors-not-reconstructed" =>
            "Some drawn lines and shapes were left out.",
        "pdf-excel-page-content-omitted" => "Content outside tables was left out.",
        "pdf-artifact-text-omitted" => "Running headers, footers or page numbers were left out.",
        "EXCEL_CSV_VALUES_ONLY" => "Only the cell values were kept.",
        "EXCEL_CSV_SHEETS_OMITTED" => "Only the first sheet was converted, because CSV holds one table.",
        _ => "Some content looks different from the original."
    };

    private static async Task<ConversionResult> RunAsync(OfficeWorkflowRequest request, string source, string failure,
        Action<string>? progress, CancellationToken cancellationToken) {
        OfficeWorkflowResult result = await Runner.RunAsync(request, progress is null ? null : new StageProgress(progress), cancellationToken).ConfigureAwait(false);
        switch (result.Status) {
            case OfficeWorkflowStatus.Completed:
                return new ConversionResult(request.ConversionRouteId!, source, result.OutputBytes, result.Diagnostics
                    .Where(static diagnostic => diagnostic.Severity != OfficeDiagnosticSeverity.Information && !RouteStatements.Contains(diagnostic.Code))
                    .Select(static diagnostic => new ConversionNote(diagnostic.Severity == OfficeDiagnosticSeverity.Error ? "error" : "warning",
                        PlainNote(diagnostic.Code), diagnostic.Code)).ToArray());
            case OfficeWorkflowStatus.Canceled:
                throw new OperationCanceledException(cancellationToken);
            default:
                bool hasPassword = request.PdfPassword is not null || request.ConversionOptions?.SourcePassword is not null;
                // A PDF that opens but keeps its content from being copied converts with its permissions password.
                bool restricted = FailedWith(result, nameof(PdfPermissionDeniedException));
                if (restricted && hasPassword)
                    throw new InvalidOperationException($"{failure}: This password opens the PDF, but doesn’t allow its content to be copied. Use its permissions password.");
                if (PasswordFailure(result, hasPassword) is { } reason) throw new OfficePasswordException("studio", reason);
                string detail = result.Diagnostics.FirstOrDefault(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error)?.Message
                    ?? result.Summary;
                throw new InvalidOperationException($"{failure}: {detail}");
        }
    }

    /// <summary>
    /// Why a protected document didn't open, or null when its password wasn't the problem. No password opens a file
    /// encrypted for the holders of certificates, which has its own reason. A PDF that opens but keeps its content from
    /// being copied needs its permissions password.
    /// </summary>
    internal static OfficePasswordFailureReason? PasswordFailure(OfficeWorkflowResult result, bool hasPassword) =>
        PasswordReason(result) is { } reason and not (OfficePasswordFailureReason.Required or OfficePasswordFailureReason.Incorrect) ? reason
            : !FailedWith(result, nameof(OfficePasswordException)) && !FailedWith(result, nameof(PdfPermissionDeniedException)) ? null
            : hasPassword ? OfficePasswordFailureReason.Incorrect : OfficePasswordFailureReason.Required;

    private static OfficePasswordFailureReason? PasswordReason(OfficeWorkflowResult result) =>
        result.Diagnostics.Select(static diagnostic => diagnostic.Details.GetValueOrDefault("passwordReason")).FirstOrDefault(static value => value is not null)
            is { } value && Enum.TryParse(value, out OfficePasswordFailureReason reason) ? reason : null;

    private static bool FailedWith(OfficeWorkflowResult result, string exception) =>
        result.Diagnostics.Any(diagnostic => diagnostic.Details.GetValueOrDefault("exceptionType") == exception);

    /// <summary>Reports each stage as the runner reaches it, on its thread, so the last one can't arrive after the result.</summary>
    private sealed class StageProgress(Action<string> report) : IProgress<OfficeWorkflowProgress> {
        public void Report(OfficeWorkflowProgress value) => report(value.Stage);
    }
}
