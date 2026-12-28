namespace OfficeIMO.Markdown;

/// <summary>
/// TeX math inline parsed from <c>$...$</c> or <c>$$...$$</c> when <see cref="MarkdownLoadOptions.Math"/> is enabled.
/// </summary>
/// <remarks>
/// The node carries TeX source only. Converters lay it out through their own math engines, and HTML output keeps
/// <c>\(...\)</c> or <c>\[...\]</c> delimiters for client-side renderers such as KaTeX or MathJax.
/// </remarks>
public sealed class MathInline : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline, ISyntaxMarkdownInline {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Creates an inline math node.</summary>
    /// <param name="source">TeX source without delimiters.</param>
    /// <param name="isDisplay">Whether the source used display delimiters (<c>$$...$$</c>).</param>
    public MathInline(string source, bool isDisplay = false) {
        Source = source ?? string.Empty;
        IsDisplay = isDisplay;
    }

    /// <summary>TeX source without delimiters.</summary>
    public string Source { get; }

    /// <summary>Whether the math uses display style (<c>$$...$$</c>).</summary>
    public bool IsDisplay { get; }

    /// <summary>Whether the source is a display environment, which takes no delimiters: it starts display math itself.</summary>
    internal bool IsEnvironment { get; init; }

    /// <summary>Source span for the TeX source between the delimiters when parsed from Markdown.</summary>
    public MarkdownSourceSpan? ContentSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 1, value); }

    private string Delimiter => IsDisplay ? "$$" : "$";

    // TeX ignores spaces at the edges of math, while the Markdown reader requires non-space characters
    // next to a single $, so the edges are trimmed to keep projected math reparsable.
    string IRenderableMarkdownInline.RenderMarkdown() => IsEnvironment ? Source : Delimiter + TrimEdges(Source) + Delimiter;

    private static string TrimEdges(string source) {
        string trimmed = source.Trim();
        int backslashes = 0;
        while (backslashes < trimmed.Length && trimmed[trimmed.Length - 1 - backslashes] == '\\') backslashes++;
        // Trimming the space of a trailing control space (\ ) would leave \ to escape the closing $.
        // An empty group keeps the explicit space and gives the closing delimiter a non-space neighbour.
        return backslashes % 2 == 1 && trimmed.Length < source.TrimStart().Length ? trimmed + " {}" : trimmed;
    }

    string IRenderableMarkdownInline.RenderHtml() {
        string source = HtmlTextEncoder.Encode(Source, HtmlRenderContext.Options);
        if (IsEnvironment) return "<span class=\"math math-display\">" + source + "</span>";
        return IsDisplay
            ? "<span class=\"math math-display\">\\[" + source + "\\]</span>"
            : "<span class=\"math math-inline\">\\(" + source + "\\)</span>";
    }

    void IPlainTextMarkdownInline.AppendPlainText(System.Text.StringBuilder sb) => sb.Append(Source);

    MarkdownSyntaxNode ISyntaxMarkdownInline.BuildSyntaxNode(MarkdownInlineSyntaxBuilderContext context, MarkdownSourceSpan? span) =>
        new MarkdownSyntaxNode(
            MarkdownSyntaxKind.InlineMath,
            span,
            Source,
            new[] { new MarkdownSyntaxNode(MarkdownSyntaxKind.InlineMathContent, ContentSourceSpan, Source) },
            this);

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (MathInline)captured;
        ContentSourceSpan = source.ContentSourceSpan;
    }
}
