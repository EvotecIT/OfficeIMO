using OfficeIMO.Drawing;
namespace OfficeIMO.OneNote.Html;

/// <summary>Visual-preserving HTML entry points backed by the native OneNote Drawing canvas.</summary>
public static partial class OneNoteVisualHtmlExtensions {
    private static string RenderVisual(string name, IEnumerable<OneNotePageReference> pages, OneNoteVisualHtmlExportOptions options,
        out OfficeConversionReport report) {
        var diagnostics = new List<OfficeImageExportDiagnostic>();
        IReadOnlyList<OneNotePageReference> list = pages.ToList();
        string html = OneNoteVisualHtmlRenderer.Render(name, list, options, diagnostics);
        report = new OfficeConversionReport("OneNote", "Html", itemsWritten: list.Count,
            diagnostics: diagnostics.Select(item => new OfficeDiagnostic(item.Code,
                item.Severity == OfficeImageExportDiagnosticSeverity.Error ? OfficeDiagnosticSeverity.Error
                : item.Severity == OfficeImageExportDiagnosticSeverity.Warning ? OfficeDiagnosticSeverity.Warning
                : OfficeDiagnosticSeverity.Information, item.Message, item.Source, "OfficeIMO.OneNote.Html", item.LossKind)));
        return html;
    }
}
