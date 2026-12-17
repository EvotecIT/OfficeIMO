using OfficeIMO.Markdown;

namespace OfficeIMO.MarkdownRenderer;

/// <summary>
/// Converts a rendered fenced code block into host-specific HTML.
/// Returning <see langword="null"/> preserves the original rendered block.
/// </summary>
public delegate string? MarkdownFencedCodeBlockHtmlRenderer(MarkdownFencedCodeBlockMatch match, MarkdownRendererOptions options);

/// <summary>
/// Builds optional HTML to append into the shell document head for a fenced code block renderer.
/// Returning <see langword="null"/> emits nothing.
/// </summary>
public delegate string? MarkdownRendererShellHeadBuilder(MarkdownRendererOptions options, MarkdownAssetMode assetMode);

/// <summary>
/// Builds optional JavaScript fragments inserted into the shell update pipeline.
/// Returning <see langword="null"/> emits nothing.
/// </summary>
public delegate string? MarkdownRendererShellUpdateScriptBuilder(MarkdownRendererOptions options);

/// <summary>
/// Defines a custom fenced code block renderer extension.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownFencedCodeBlockRenderer {
    /// <summary>
    /// Creates a new fenced code block renderer.
    /// </summary>
    public MarkdownFencedCodeBlockRenderer(string name, IEnumerable<string> languages, MarkdownFencedCodeBlockHtmlRenderer renderHtml) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        ArgumentNullException.ThrowIfNull(languages);

        RenderHtml = renderHtml ?? throw new ArgumentNullException(nameof(renderHtml));

        var normalized = new List<string>();
        foreach (var language in languages) {
            var value = (language ?? string.Empty).Trim();
            if (value.Length == 0) {
                continue;
            }

            var exists = false;
            for (int i = 0; i < normalized.Count; i++) {
                if (string.Equals(normalized[i], value, StringComparison.OrdinalIgnoreCase)) {
                    exists = true;
                    break;
                }
            }

            if (!exists) {
                normalized.Add(value);
            }
        }

        if (normalized.Count == 0) {
            throw new ArgumentException("At least one fenced code block language is required.", nameof(languages));
        }

        Name = name.Trim();
        Languages = normalized;
        SemanticKind = normalized[0];
    }

    /// <summary>
    /// Friendly renderer name used for diagnostics and documentation.
    /// </summary>
    public string Name { get; }

    /// <summary>
    /// Fenced code block languages handled by this renderer.
    /// </summary>
    public IReadOnlyList<string> Languages { get; }

    /// <summary>
    /// Semantic fenced-block kind used when the markdown reader materializes matching fences into AST nodes.
    /// Defaults to the first registered language.
    /// </summary>
    public string SemanticKind { get; set; }

    /// <summary>
    /// HTML conversion callback invoked for each matching rendered code block.
    /// </summary>
    public MarkdownFencedCodeBlockHtmlRenderer RenderHtml { get; }

    /// <summary>
    /// True for the built-in renderers, which read only the fence language, info and content and
    /// never the source spans on the match.
    /// </summary>
    internal bool ReadsFenceContentOnly { get; set; }

    /// <summary>
    /// Optional shell head HTML builder invoked by <see cref="MarkdownRenderer.BuildShellHtml(string?, MarkdownRendererOptions?)"/>.
    /// </summary>
    public MarkdownRendererShellHeadBuilder? BuildShellHeadHtml { get; set; }

    /// <summary>
    /// Optional JavaScript emitted before <c>root.innerHTML = newBodyHtml;</c> in the shell update pipeline.
    /// </summary>
    public MarkdownRendererShellUpdateScriptBuilder? BuildBeforeContentReplaceScript { get; set; }

    /// <summary>
    /// Optional JavaScript emitted after <c>root.innerHTML = newBodyHtml;</c> in the shell update pipeline.
    /// </summary>
    public MarkdownRendererShellUpdateScriptBuilder? BuildAfterContentReplaceScript { get; set; }
}
