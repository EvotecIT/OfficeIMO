using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;
using OfficeIMO.MarkdownRenderer.IntelligenceX;

namespace OfficeIMO.Tests;

/// <summary>Exports a transcript the way an application does it, with public API only.</summary>
internal static class MarkdownTranscriptExport {
    public static string ToMarkdown(
        string markdown,
        MarkdownVisualFenceLanguageMode visualFences = MarkdownVisualFenceLanguageMode.IntelligenceXAliasFence) {
        var options = new MarkdownLoadOptions();
        options.DocumentTransforms.Add(new MarkdownJsonVisualCodeBlockTransform(visualFences));
        options.ApplyPlugin(IntelligenceXMarkdownRenderer.TranscriptPlugin);
        return MarkdownDocument.Parse(markdown, options).ToMarkdown();
    }
}
