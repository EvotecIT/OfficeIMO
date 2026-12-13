using OfficeIMO.Markdown;
using OfficeIMO.Html;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Html;

/// <summary>Converts typed offline OneNote models to HTML through the shared Markdown model.</summary>
public static partial class OneNoteHtmlConverterExtensions {
    private static MarkdownHtmlExportOptions RenderOptions(OneNoteHtmlExportOptions? options) {
        var copy = options?.HtmlOptions?.CloneForRender() ?? new MarkdownHtmlExportOptions();
        if (options?.Fragment != true) copy.Kind = MarkdownHtmlKind.Document;
        // Links to other pages, sections and paragraphs use the onenote: scheme; keep them so a host can map them.
        if (!copy.AdditionalAllowedLinkSchemes.Contains(OneNoteLinkScheme, StringComparer.OrdinalIgnoreCase)) copy.AdditionalAllowedLinkSchemes.Add(OneNoteLinkScheme);
        return copy;
    }

    internal const string OneNoteLinkScheme = "onenote";
    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this OneNoteSection section, OneNoteHtmlExportOptions? options) {
        ArgumentNullException.ThrowIfNull(section);
        PreparedHtml projection = Prepare(section, options?.ProjectionOptions, options?.EmbedImages ?? true);
        return new HtmlTextConversionResult(Render(projection, options), CreateHtmlDiagnostics(projection, section));
    }

    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this OneNoteNotebook notebook, OneNoteHtmlExportOptions? options) {
        ArgumentNullException.ThrowIfNull(notebook);
        PreparedHtml projection = Prepare(notebook, options?.ProjectionOptions, options?.EmbedImages ?? true);
        return new HtmlTextConversionResult(Render(projection, options), CreateHtmlDiagnostics(projection, notebook));
    }

    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this OneNoteSection section,
        OneNoteMarkdownExportOptions? projectionOptions = null, MarkdownHtmlExportOptions? htmlOptions = null, bool fragment = false) =>
        section.ConvertToHtmlWithEvidence(new OneNoteHtmlExportOptions { ProjectionOptions = projectionOptions, HtmlOptions = htmlOptions, Fragment = fragment });

    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this OneNoteNotebook notebook,
        OneNoteMarkdownExportOptions? projectionOptions = null, MarkdownHtmlExportOptions? htmlOptions = null, bool fragment = false) =>
        notebook.ConvertToHtmlWithEvidence(new OneNoteHtmlExportOptions { ProjectionOptions = projectionOptions, HtmlOptions = htmlOptions, Fragment = fragment });

    private static string Render(PreparedHtml projection, OneNoteHtmlExportOptions? options) =>
        projection.Document.ToHtml(RenderOptions(options));

    private static byte[] Utf8(string value) => new UTF8Encoding(false).GetBytes(value);

    private static PreparedHtml Prepare(OneNoteSection section, OneNoteMarkdownExportOptions? options, bool embedImages) {
        ArgumentNullException.ThrowIfNull(section);
        OneNoteMarkdownExportOptions operation = CreateCachedOptions(options, embedImages);
        OneNoteMarkdownConversionResult projection = section.ConvertToMarkdownWithEvidence(operation);
        return new PreparedHtml(OneNoteSemanticHtmlRenderer.CreateDocument(section, operation), projection, operation);
    }

    private static PreparedHtml Prepare(OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options, bool embedImages) {
        ArgumentNullException.ThrowIfNull(notebook);
        OneNoteMarkdownExportOptions operation = CreateCachedOptions(options, embedImages);
        OneNoteMarkdownConversionResult projection = notebook.ConvertToMarkdownWithEvidence(operation);
        return new PreparedHtml(OneNoteSemanticHtmlRenderer.CreateDocument(notebook, operation), projection, operation);
    }

    private static OneNoteMarkdownExportOptions CreateCachedOptions(OneNoteMarkdownExportOptions? options, bool embedImages) {
        OneNoteMarkdownExportOptions operation = OneNoteMarkdownExportOptions.CreateEffective(options);
        Func<OneNoteBinaryElement, string?>? resolver = OneNoteEmbeddedAssets.Compose(operation.AssetUriResolver, embedImages || operation.EmbedsImages);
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
        HtmlDiagnosticSeverity severity = diagnostic.Severity == OneNoteDiagnosticSeverity.Error
            ? HtmlDiagnosticSeverity.Error
            : diagnostic.Severity == OneNoteDiagnosticSeverity.Warning
                ? HtmlDiagnosticSeverity.Warning
                : HtmlDiagnosticSeverity.Info;
        OfficeConversionLossKind lossKind = severity == HtmlDiagnosticSeverity.Error
            ? OfficeConversionLossKind.Failure
            : severity == HtmlDiagnosticSeverity.Warning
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

    private static void Write(Stream stream, byte[] bytes) {
        ArgumentNullException.ThrowIfNull(stream);
        stream.Write(bytes, 0, bytes.Length);
    }

    private static Task WriteAsync(Stream stream, byte[] bytes, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        return stream.WriteAsync(bytes, 0, bytes.Length, cancellationToken);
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
