using OfficeIMO.Core.Internal;
using OfficeIMO.Markdown;

namespace OfficeIMO.OneNote.Markdown;

/// <summary>Converts typed offline OneNote models through the first-party Markdown model.</summary>
public static partial class OneNoteMarkdownConverterExtensions {
    internal static OneNoteMarkdownConversionResult ConvertToMarkdownWithEvidence(this OneNoteSection section, OneNoteMarkdownExportOptions? options) =>
        ConvertToMarkdownWithEvidence(section, options, out _);

    internal static OneNoteMarkdownConversionResult ConvertToMarkdownWithEvidence(this OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options) =>
        ConvertToMarkdownWithEvidence(notebook, options, out _);

    private static OneNoteMarkdownConversionResult ConvertToMarkdownWithEvidence(OneNoteSection section, OneNoteMarkdownExportOptions? options, out string text) {
        ArgumentNullException.ThrowIfNull(section);
        OneNoteMarkdownExportOptions operation = CreateTrackedOptions(options, out HashSet<OneNoteBinaryElement> resolvedAssets);
        text = OneNoteMarkdownProjection.Project(section, operation);
        return new OneNoteMarkdownConversionResult(MarkdownDocument.Parse(text, CreateLoadOptions()), OneNoteMarkdownDiagnosticCollector.Collect(section, operation, resolvedAssets));
    }

    private static OneNoteMarkdownConversionResult ConvertToMarkdownWithEvidence(OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options, out string text) {
        ArgumentNullException.ThrowIfNull(notebook);
        OneNoteMarkdownExportOptions operation = CreateTrackedOptions(options, out HashSet<OneNoteBinaryElement> resolvedAssets);
        text = OneNoteMarkdownProjection.Project(notebook, operation);
        return new OneNoteMarkdownConversionResult(MarkdownDocument.Parse(text, CreateLoadOptions()), OneNoteMarkdownDiagnosticCollector.Collect(notebook, operation, resolvedAssets));
    }

    internal static string ConvertToMarkdownText(OneNoteSection section, OneNoteMarkdownExportOptions? options) {
        ArgumentNullException.ThrowIfNull(section);
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            OneNoteMarkdownExportOptions operation = CreateTrackedOptions(options, out HashSet<OneNoteBinaryElement> resolvedAssets);
            string text = OneNoteMarkdownProjection.Project(section, operation);
            return OfficeConversionOutput.CompleteText(text, new OneNoteMarkdownConversionReport(
                OneNoteMarkdownDiagnosticCollector.Collect(section, operation, resolvedAssets)), operation, null, out report);
        });
    }

    internal static string ConvertToMarkdownText(OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options) {
        ArgumentNullException.ThrowIfNull(notebook);
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            OneNoteMarkdownExportOptions operation = CreateTrackedOptions(options, out HashSet<OneNoteBinaryElement> resolvedAssets);
            string text = OneNoteMarkdownProjection.Project(notebook, operation);
            return OfficeConversionOutput.CompleteText(text, new OneNoteMarkdownConversionReport(
                OneNoteMarkdownDiagnosticCollector.Collect(notebook, operation, resolvedAssets)), operation, null, out report);
        });
    }

    // Note text such as "Name: Bob" is a paragraph, not a definition term; reading consecutive
    // label lines as a definition list would also escape the images that follow them.
    private static MarkdownLoadOptions CreateLoadOptions() => new MarkdownLoadOptions { DefinitionLists = false };

    private static OneNoteMarkdownExportOptions CreateTrackedOptions(
        OneNoteMarkdownExportOptions? options,
        out HashSet<OneNoteBinaryElement> resolvedAssets) {
        OneNoteMarkdownExportOptions operation = OneNoteMarkdownExportOptions.CreateEffective(options);
        resolvedAssets = new HashSet<OneNoteBinaryElement>();
        Func<OneNoteBinaryElement, string?>? resolver = OneNoteEmbeddedAssets.Compose(operation.AssetUriResolver, operation.EmbedsImages);
        operation.ImageExportMode = OfficeImageExportMode.Placeholder;
        operation.AssetUriResolver = resolver;
        if (resolver == null) return operation;

        HashSet<OneNoteBinaryElement> outcomes = resolvedAssets;
        operation.AssetUriResolver = element => {
            string? uri = resolver(element);
            if (uri != null) outcomes.Add(element);
            return uri;
        };
        return operation;
    }
}
