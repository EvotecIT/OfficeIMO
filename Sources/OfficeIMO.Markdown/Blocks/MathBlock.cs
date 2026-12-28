namespace OfficeIMO.Markdown;

/// <summary>
/// Display math block when <see cref="MarkdownLoadOptions.Math"/> is enabled: TeX delimited by <c>$$</c>, or a TeX display
/// environment such as <c>align</c> that stands without delimiters.
/// </summary>
/// <remarks>
/// The block carries TeX source only. Converters lay it out through their own math engines, and HTML output keeps
/// <c>\[...\]</c> delimiters, or the bare environment, for client-side renderers such as KaTeX or MathJax. Display math from
/// <c>```math</c> fences and from LaTeX or AsciiDoc projections uses <see cref="SemanticFencedBlock"/> with the
/// <c>math</c> semantic kind.
/// </remarks>
public sealed class MathBlock : MarkdownBlock, IMarkdownBlock, ISyntaxMarkdownBlock {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Creates a display math block.</summary>
    /// <param name="content">TeX source without the <c>$$</c> delimiters.</param>
    public MathBlock(string content) {
        Content = (content ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');
    }

    /// <summary>TeX source without the <c>$$</c> delimiters. A bare environment includes its <c>\begin</c> and <c>\end</c>.</summary>
    public string Content { get; }

    /// <summary>Source span for the TeX source when parsed from Markdown.</summary>
    public MarkdownSourceSpan? ContentSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 3, value); }

    /// <summary>Source span for the opening <c>$$</c> delimiter when parsed from Markdown.</summary>
    public MarkdownSourceSpan? OpeningDelimiterSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 3, value); }

    /// <summary>Source span for the closing <c>$$</c> delimiter when parsed from Markdown.</summary>
    public MarkdownSourceSpan? ClosingDelimiterSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 2); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 2, 3, value); }

    /// <summary>Whether both delimiters and the source share one line (<c>$$x$$</c>).</summary>
    internal bool IsSingleLine { get; set; }

    /// <summary>Whether the source is a display environment written without <c>$$</c> delimiters.</summary>
    internal bool IsEnvironment { get; set; }

    internal int IndentColumns { get; set; }

    /// <summary>The number of characters after an environment on its last line, all white space.</summary>
    internal int TrailingCharacters { get; set; }

    /// <summary>Whether an environment that starts display math on its own in TeX begins here. Others, such as <c>bmatrix</c>, need math around them.</summary>
    internal static bool StartsDisplayEnvironment(string text, int index, out string name) {
        name = string.Empty;
        int nameStart = index + 7, nameEnd;
        if (string.CompareOrdinal(text, index, "\\begin{", 0, 7) != 0 || (nameEnd = text.IndexOf('}', nameStart)) < 0) return false;
        name = text.Substring(nameStart, nameEnd - nameStart);
        string plainName = name.EndsWith("*", StringComparison.Ordinal) ? name.Substring(0, name.Length - 1) : name;
        return plainName is "equation" or "align" or "gather" or "multline" or "eqnarray" or "alignat" or "flalign" or "displaymath" or "math";
    }

    /// <summary>Whether the whole TeX source is one such environment, which the Markdown reader reads back as math.</summary>
    internal static bool IsDisplayEnvironment(string source) {
        if (!StartsDisplayEnvironment(source, 0, out string name)) return false;
        string[] lines = source.Split('\n');
        for (int index = 0; index < lines.Length; index++) {
            if (string.IsNullOrWhiteSpace(lines[index]) || index > 0 && lines[index].TrimStart().StartsWith("\\begin{" + name + "}", StringComparison.Ordinal)) return false;
            int end = FindEnvironmentEnd(lines[index], name);
            if (end >= 0) return index == lines.Length - 1 && end == RemoveComment(lines[index]).TrimEnd().Length;
        }
        return false;
    }

    /// <summary>The position after the command that closes the environment, or -1 when the line has none outside a comment.</summary>
    internal static int FindEnvironmentEnd(string line, string name) {
        string closing = "\\end{" + name + "}";
        if (line.IndexOf(closing, StringComparison.Ordinal) < 0) return -1;
        line = RemoveComment(line);
        for (int index = 0; index < line.Length; index++) {
            if (line[index] != '\\') continue;
            if (string.CompareOrdinal(line, index, closing, 0, closing.Length) == 0) return index + closing.Length;
            index++;
        }
        return -1;
    }

    /// <summary>The line up to its TeX comment. A percent sign after a backslash is a character.</summary>
    internal static string RemoveComment(string line) {
        for (int index = 0; index < line.Length; index++) {
            if (line[index] == '%') return line.Substring(0, index);
            if (line[index] == '\\') index++;
        }
        return line;
    }

    string IMarkdownBlock.RenderMarkdown() =>
        IsEnvironment ? Content
            : IsSingleLine && Content.IndexOf('\n') < 0
            ? "$$" + Content + "$$"
            : "$$\n" + Content + "\n$$";

    string IMarkdownBlock.RenderHtml() =>
        // The environment starts display math itself; inside other delimiters TeX rejects it.
        "<div class=\"math math-display\">" + (IsEnvironment ? string.Empty : "\\[") +
        HtmlTextEncoder.Encode(Content, HtmlRenderContext.Options) + (IsEnvironment ? string.Empty : "\\]") + "</div>";

    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) {
        ComputeSourceSpans(span);
        var children = new List<MarkdownSyntaxNode>(3);
        if (OpeningDelimiterSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.MathBlockDelimiter, OpeningDelimiterSourceSpan, "$$"));
        }

        children.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.MathBlockContent, ContentSourceSpan, Content));
        if (ClosingDelimiterSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.MathBlockDelimiter, ClosingDelimiterSourceSpan, "$$"));
        }

        return new MarkdownSyntaxNode(MarkdownSyntaxKind.MathBlock, span, Content, children, this);
    }

    private void ComputeSourceSpans(MarkdownSourceSpan? span) {
        OpeningDelimiterSourceSpan = null;
        ClosingDelimiterSourceSpan = null;
        ContentSourceSpan = null;
        if (!span.HasValue) {
            return;
        }

        MarkdownSourceSpan value = span.Value;
        if (!value.StartColumn.HasValue) {
            ContentSourceSpan = value;
            return;
        }

        int startColumn = value.StartColumn.Value + IndentColumns;
        int? startOffset = value.StartOffset.HasValue ? value.StartOffset.Value + IndentColumns : null;
        if (IsEnvironment) {
            ContentSourceSpan = new MarkdownSourceSpan(value.StartLine, startColumn, value.EndLine, value.EndColumn!.Value - TrailingCharacters,
                startOffset, value.EndOffset - TrailingCharacters);
            return;
        }

        OpeningDelimiterSourceSpan = new MarkdownSourceSpan(value.StartLine, startColumn, value.StartLine, startColumn + 1,
            startOffset, startOffset + 1);
        if (IsSingleLine) {
            int contentStart = startColumn + 2;
            if (Content.Length > 0) {
                ContentSourceSpan = new MarkdownSourceSpan(value.StartLine, contentStart, value.StartLine, contentStart + Content.Length - 1,
                    startOffset + 2, startOffset + 1 + Content.Length);
            }

            int closingStart = contentStart + Content.Length;
            ClosingDelimiterSourceSpan = new MarkdownSourceSpan(value.StartLine, closingStart, value.StartLine, closingStart + 1,
                startOffset + 2 + Content.Length, startOffset + 3 + Content.Length);
            return;
        }

        int contentLines = Content.Length == 0 ? 0 : Content.Split('\n').Length;
        if (contentLines > 0) {
            int lastLength = Content.Length - (Content.LastIndexOf('\n') + 1);
            ContentSourceSpan = new MarkdownSourceSpan(value.StartLine + 1, 1, value.StartLine + contentLines, Math.Max(1, lastLength));
        }

        int closingLine = value.StartLine + contentLines + 1;
        if (closingLine <= value.EndLine) {
            ClosingDelimiterSourceSpan = new MarkdownSourceSpan(closingLine, startColumn, closingLine, startColumn + 1);
        }
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (MathBlock)captured;
        ContentSourceSpan = source.ContentSourceSpan;
        OpeningDelimiterSourceSpan = source.OpeningDelimiterSourceSpan;
        ClosingDelimiterSourceSpan = source.ClosingDelimiterSourceSpan;
    }
}
