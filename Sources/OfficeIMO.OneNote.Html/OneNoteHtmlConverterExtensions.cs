using OfficeIMO.Markdown;
using OfficeIMO.Html;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Html;

/// <summary>Converts typed offline OneNote models to HTML through the shared Markdown model.</summary>
public static partial class OneNoteHtmlConverterExtensions {
    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this OneNoteSection section, OneNoteHtmlExportOptions? options) {
        ArgumentNullException.ThrowIfNull(section);
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        PreparedHtml projection = Prepare(section, effective.ProjectionOptions);
        return new HtmlTextConversionResult(projection.Document.ToHtml(effective.HtmlOptions), CreateHtmlDiagnostics(projection, section));
    }

    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this OneNoteNotebook notebook, OneNoteHtmlExportOptions? options) {
        ArgumentNullException.ThrowIfNull(notebook);
        OneNoteHtmlExportOptions effective = OneNoteHtmlExportOptions.CreateEffective(options);
        PreparedHtml projection = Prepare(notebook, effective.ProjectionOptions);
        return new HtmlTextConversionResult(projection.Document.ToHtml(effective.HtmlOptions), CreateHtmlDiagnostics(projection, notebook));
    }

    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this OneNoteSection section,
        OneNoteMarkdownExportOptions? projectionOptions = null, MarkdownHtmlExportOptions? htmlOptions = null, bool fragment = false) =>
        section.ConvertToHtmlWithEvidence(CreateOptions(projectionOptions, htmlOptions, fragment));

    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this OneNoteNotebook notebook,
        OneNoteMarkdownExportOptions? projectionOptions = null, MarkdownHtmlExportOptions? htmlOptions = null, bool fragment = false) =>
        notebook.ConvertToHtmlWithEvidence(CreateOptions(projectionOptions, htmlOptions, fragment));

    private static OneNoteHtmlExportOptions CreateOptions(OneNoteMarkdownExportOptions? projectionOptions, MarkdownHtmlExportOptions? htmlOptions, bool fragment) {
        var options = new OneNoteHtmlExportOptions();
        if (projectionOptions != null) options.ProjectionOptions = projectionOptions;
        if (htmlOptions != null) options.HtmlOptions = htmlOptions.Clone();
        options.HtmlOptions.DocumentOutput.Shell = fragment ? OfficeHtmlShell.Fragment : OfficeHtmlShell.Document;
        return options;
    }

    private static PreparedHtml Prepare(OneNoteSection section, OneNoteMarkdownExportOptions options) {
        ArgumentNullException.ThrowIfNull(section);
        OneNoteMarkdownExportOptions operation = CreateCachedOptions(options);
        OneNoteMarkdownConversionResult projection = section.ConvertToMarkdownWithEvidence(operation);
        return new PreparedHtml(OneNoteSemanticHtmlRenderer.CreateDocument(section, operation), projection, operation);
    }

    private static PreparedHtml Prepare(OneNoteNotebook notebook, OneNoteMarkdownExportOptions options) {
        ArgumentNullException.ThrowIfNull(notebook);
        OneNoteMarkdownExportOptions operation = CreateCachedOptions(options);
        OneNoteMarkdownConversionResult projection = notebook.ConvertToMarkdownWithEvidence(operation);
        return new PreparedHtml(OneNoteSemanticHtmlRenderer.CreateDocument(notebook, operation), projection, operation);
    }

    private static OneNoteMarkdownExportOptions CreateCachedOptions(OneNoteMarkdownExportOptions options) {
        OneNoteMarkdownExportOptions operation = OneNoteMarkdownExportOptions.CreateEffective(options);
        Func<OneNoteBinaryElement, string?>? resolver = OneNoteEmbeddedAssets.Compose(operation.AssetUriResolver, operation.EmbedsImages);
        operation.ImageExportMode = OfficeImageExportMode.Placeholder;
        operation.AssetUriResolver = resolver;
        if (resolver == null) return operation;
        var cache = new Dictionary<OneNoteBinaryElement, string?>();
        operation.AssetUriResolver = element => {
            if (cache.TryGetValue(element, out string? value)) return value;
            value = resolver(element);
            cache[element] = value;
            return value;
        };
        return operation;
    }

    private static IEnumerable<HtmlDiagnostic> CreateHtmlDiagnostics(PreparedHtml projection, OneNoteSection section) =>
        projection.Projection.Diagnostics
            .Where(diagnostic => diagnostic.Code != "ONENOTE_MARKDOWN_FORMATTING_SIMPLIFIED")
            .Select(ToHtmlDiagnostic)
            .Concat(OneNoteHtmlDiagnosticCollector.Collect(section, projection.Options));

    private static IEnumerable<HtmlDiagnostic> CreateHtmlDiagnostics(PreparedHtml projection, OneNoteNotebook notebook) =>
        projection.Projection.Diagnostics
            .Where(diagnostic => diagnostic.Code != "ONENOTE_MARKDOWN_FORMATTING_SIMPLIFIED")
            .Select(ToHtmlDiagnostic)
            .Concat(OneNoteHtmlDiagnosticCollector.Collect(notebook, projection.Options));

    private static HtmlDiagnostic ToHtmlDiagnostic(OneNoteMarkdownDiagnostic diagnostic) {
        OfficeDiagnosticSeverity severity = diagnostic.Severity == OfficeDiagnosticSeverity.Error
            ? OfficeDiagnosticSeverity.Error
            : diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                ? OfficeDiagnosticSeverity.Warning
                : OfficeDiagnosticSeverity.Information;
        OfficeConversionLossKind lossKind = severity == OfficeDiagnosticSeverity.Error
            ? OfficeConversionLossKind.Failure
            : severity == OfficeDiagnosticSeverity.Warning
                ? OfficeConversionLossKind.Approximation
                : OfficeConversionLossKind.None;
        return new HtmlDiagnostic(
            "OfficeIMO.OneNote.Html",
            diagnostic.Code,
            diagnostic.Message,
            severity,
            diagnostic.Source,
            lossKind: lossKind);
    }

    private sealed class PreparedHtml {
        internal PreparedHtml(MarkdownDocument document, OneNoteMarkdownConversionResult projection, OneNoteMarkdownExportOptions options) {
            Document = document;
            Projection = projection;
            Options = options;
        }

        internal MarkdownDocument Document { get; }
        internal OneNoteMarkdownConversionResult Projection { get; }
        internal OneNoteMarkdownExportOptions Options { get; }
    }
}
