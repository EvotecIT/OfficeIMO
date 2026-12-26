namespace OfficeIMO.Markdown;

/// <summary>
/// Markdown heading (ATX) block, levels 1–6.
/// </summary>
public sealed class HeadingBlock : MarkdownBlock, IMarkdownBlock, ISyntaxMarkdownBlock, IContextualHtmlMarkdownBlock, IHeadingMarkdownBlock, IHtmlAppendableContextualMarkdownBlock {
    private HeadingBlockSyntaxMetadata? _syntaxMetadata;

    // Source details of the parse; reading them captures deferred source information.
    private HeadingBlockSyntaxMetadata? SourceMetadata {
        get => ReadSourceInformation(ref _syntaxMetadata);
        set => WriteSourceInformation(ref _syntaxMetadata, value);
    }

    /// <summary>Heading level constrained to [1,6].</summary>
    public int Level { get; }
    /// <summary>Inline content owned by this heading.</summary>
    public InlineSequence Inlines { get; }
    /// <summary>Plain-text heading text for compatibility, slugs, and TOC labels.</summary>
    public string Text { get; }
    internal bool HasLevelSourceInfo => SourceMetadata?.HasLevelSourceInfo == true;
    internal int LevelSourceLineOffset => SourceMetadata?.LevelSourceLineOffset ?? 0;
    internal int LevelSourceStartColumn => SourceMetadata?.LevelSourceStartColumn ?? 0;
    internal int LevelSourceEndColumn => SourceMetadata?.LevelSourceEndColumn ?? 0;
    internal bool HasOpeningMarkerSourceInfo => SourceMetadata?.HasOpeningMarkerSourceInfo == true;
    internal int OpeningMarkerSourceLineOffset => SourceMetadata?.OpeningMarkerSourceLineOffset ?? 0;
    internal int OpeningMarkerSourceStartColumn => SourceMetadata?.OpeningMarkerSourceStartColumn ?? 0;
    internal int OpeningMarkerSourceEndColumn => SourceMetadata?.OpeningMarkerSourceEndColumn ?? 0;
    internal bool HasSetextUnderlineMarkerSourceInfo => SourceMetadata?.HasSetextUnderlineMarkerSourceInfo == true;
    internal int SetextUnderlineMarkerSourceLineOffset => SourceMetadata?.SetextUnderlineMarkerSourceLineOffset ?? 0;
    internal int SetextUnderlineMarkerSourceStartColumn => SourceMetadata?.SetextUnderlineMarkerSourceStartColumn ?? 0;
    internal int SetextUnderlineMarkerSourceEndColumn => SourceMetadata?.SetextUnderlineMarkerSourceEndColumn ?? 0;
    internal bool HasTextSourceInfo => SourceMetadata?.HasTextSourceInfo == true;
    internal int TextSourceLineOffset => SourceMetadata?.TextSourceLineOffset ?? 0;
    internal int TextSourceEndLineOffset => SourceMetadata?.TextSourceEndLineOffset ?? 0;
    internal int TextSourceStartColumn => SourceMetadata?.TextSourceStartColumn ?? 0;
    internal int TextSourceEndColumn => SourceMetadata?.TextSourceEndColumn ?? 0;
    internal bool HasClosingMarkerSourceInfo => SourceMetadata?.HasClosingMarkerSourceInfo == true;
    internal int ClosingMarkerSourceLineOffset => SourceMetadata?.ClosingMarkerSourceLineOffset ?? 0;
    internal int ClosingMarkerSourceStartColumn => SourceMetadata?.ClosingMarkerSourceStartColumn ?? 0;
    internal int ClosingMarkerSourceEndColumn => SourceMetadata?.ClosingMarkerSourceEndColumn ?? 0;
    internal bool SuppressAutoIdentifier { get; private set; }
    /// <summary>Source span for the heading marker or setext underline that determines the level.</summary>
    public MarkdownSourceSpan? LevelSourceSpan {
        get => SourceMetadata?.LevelSourceSpan;
        private set => SetSyntaxValue(value, static (metadata, current) => metadata.LevelSourceSpan = current);
    }
    /// <summary>Source span for the heading text payload.</summary>
    public MarkdownSourceSpan? TextSourceSpan {
        get => SourceMetadata?.TextSourceSpan;
        private set => SetSyntaxValue(value, static (metadata, current) => metadata.TextSourceSpan = current);
    }
    /// <summary>Source span for the ATX opening marker token when parsed from markdown.</summary>
    public MarkdownSourceSpan? OpeningMarkerSourceSpan {
        get => SourceMetadata?.OpeningMarkerSourceSpan;
        private set => SetSyntaxValue(value, static (metadata, current) => metadata.OpeningMarkerSourceSpan = current);
    }
    /// <summary>Exact ATX opening marker token when parsed from markdown.</summary>
    public string? OpeningMarkerText {
        get => SourceMetadata?.OpeningMarkerText;
        private set => SetSyntaxValue(value, static (metadata, current) => metadata.OpeningMarkerText = current);
    }
    /// <summary>Source span for a Setext underline marker token when parsed from markdown.</summary>
    public MarkdownSourceSpan? SetextUnderlineMarkerSourceSpan {
        get => SourceMetadata?.SetextUnderlineMarkerSourceSpan;
        private set => SetSyntaxValue(value, static (metadata, current) => metadata.SetextUnderlineMarkerSourceSpan = current);
    }
    /// <summary>Exact Setext underline marker token when parsed from markdown.</summary>
    public string? SetextUnderlineMarkerText {
        get => SourceMetadata?.SetextUnderlineMarkerText;
        private set => SetSyntaxValue(value, static (metadata, current) => metadata.SetextUnderlineMarkerText = current);
    }
    /// <summary>Source span for an optional ATX closing marker token when parsed from markdown.</summary>
    public MarkdownSourceSpan? ClosingMarkerSourceSpan {
        get => SourceMetadata?.ClosingMarkerSourceSpan;
        private set => SetSyntaxValue(value, static (metadata, current) => metadata.ClosingMarkerSourceSpan = current);
    }
    /// <summary>Exact optional ATX closing marker token when parsed from markdown.</summary>
    public string? ClosingMarkerText {
        get => SourceMetadata?.ClosingMarkerText;
        private set => SetSyntaxValue(value, static (metadata, current) => metadata.ClosingMarkerText = current);
    }
    /// <summary>
    /// Creates a new heading block.
    /// </summary>
    /// <param name="level">Desired level; constrained to [1,6].</param>
    /// <param name="text">Heading text.</param>
    public HeadingBlock(int level, string text)
        : this(level, CreateTextInlines(text)) {
    }

    /// <summary>
    /// Creates a new heading block from parsed inline content.
    /// </summary>
    /// <param name="level">Desired level; constrained to [1,6].</param>
    /// <param name="inlines">Inline content.</param>
    public HeadingBlock(int level, InlineSequence inlines) {
        // Manual clamp to support netstandard2.0 where Math.Clamp may not exist.
        if (level < 1) level = 1; else if (level > 6) level = 6;
        Level = level;
        Inlines = inlines ?? new InlineSequence();
        Text = Inlines.NodeCount == 1 && Inlines.NodeAt(0) is MarkdownTextRun textRun
            ? textRun.Text
            : InlinePlainText.Extract(Inlines);
        TextSourceSpan = Inlines.SourceSpan;
    }

    internal void SetLevelSourceInfo(int lineOffset, int startColumn, int endColumn) {
        var metadata = SyntaxMetadata;
        metadata.HasLevelSourceInfo = true;
        metadata.LevelSourceLineOffset = Math.Max(0, lineOffset);
        metadata.LevelSourceStartColumn = Math.Max(1, startColumn);
        metadata.LevelSourceEndColumn = Math.Max(metadata.LevelSourceStartColumn, endColumn);
    }

    internal void SetOpeningMarkerSourceInfo(int lineOffset, int startColumn, int endColumn, MarkdownSourceSpan? sourceSpan = null) {
        var metadata = SyntaxMetadata;
        metadata.HasOpeningMarkerSourceInfo = true;
        metadata.OpeningMarkerSourceLineOffset = Math.Max(0, lineOffset);
        metadata.OpeningMarkerSourceStartColumn = Math.Max(1, startColumn);
        metadata.OpeningMarkerSourceEndColumn = Math.Max(metadata.OpeningMarkerSourceStartColumn, endColumn);
        OpeningMarkerSourceSpan = sourceSpan;
        LevelSourceSpan = sourceSpan ?? LevelSourceSpan;
        OpeningMarkerText = new string('#', metadata.OpeningMarkerSourceEndColumn - metadata.OpeningMarkerSourceStartColumn + 1);
    }

    internal void SetSetextUnderlineMarkerSourceInfo(int lineOffset, int startColumn, int endColumn, string markerText, MarkdownSourceSpan? sourceSpan = null) {
        var metadata = SyntaxMetadata;
        metadata.HasSetextUnderlineMarkerSourceInfo = true;
        metadata.SetextUnderlineMarkerSourceLineOffset = Math.Max(0, lineOffset);
        metadata.SetextUnderlineMarkerSourceStartColumn = Math.Max(1, startColumn);
        metadata.SetextUnderlineMarkerSourceEndColumn = Math.Max(metadata.SetextUnderlineMarkerSourceStartColumn, endColumn);
        SetextUnderlineMarkerSourceSpan = sourceSpan;
        LevelSourceSpan = sourceSpan ?? LevelSourceSpan;
        SetextUnderlineMarkerText = markerText ?? string.Empty;
    }

    internal void SetTextSourceInfo(int lineOffset, int startColumn, int endColumn) {
        SetTextSourceInfo(lineOffset, startColumn, lineOffset, endColumn);
    }

    internal void SetTextSourceInfo(int startLineOffset, int startColumn, int endLineOffset, int endColumn) {
        var metadata = SyntaxMetadata;
        metadata.HasTextSourceInfo = true;
        metadata.TextSourceLineOffset = Math.Max(0, startLineOffset);
        metadata.TextSourceEndLineOffset = Math.Max(metadata.TextSourceLineOffset, endLineOffset);
        metadata.TextSourceStartColumn = Math.Max(1, startColumn);
        metadata.TextSourceEndColumn = Math.Max(1, endColumn);
        if (metadata.TextSourceEndLineOffset == metadata.TextSourceLineOffset) {
            metadata.TextSourceEndColumn = Math.Max(metadata.TextSourceStartColumn, metadata.TextSourceEndColumn);
        }

        TextSourceSpan = Inlines.SourceSpan ?? TextSourceSpan;
    }

    internal void SetClosingMarkerSourceInfo(int lineOffset, int startColumn, int endColumn, MarkdownSourceSpan? sourceSpan = null) {
        var metadata = SyntaxMetadata;
        metadata.HasClosingMarkerSourceInfo = true;
        metadata.ClosingMarkerSourceLineOffset = Math.Max(0, lineOffset);
        metadata.ClosingMarkerSourceStartColumn = Math.Max(1, startColumn);
        metadata.ClosingMarkerSourceEndColumn = Math.Max(metadata.ClosingMarkerSourceStartColumn, endColumn);
        ClosingMarkerSourceSpan = sourceSpan;
        ClosingMarkerText = new string('#', metadata.ClosingMarkerSourceEndColumn - metadata.ClosingMarkerSourceStartColumn + 1);
    }

    internal void SuppressAutomaticIdentifier() {
        SuppressAutoIdentifier = true;
    }

    internal void OffsetRelativeSourceInfoLines(int lineOffsetDelta) {
        if (lineOffsetDelta <= 0 || SourceMetadata == null) {
            return;
        }

        if (SourceMetadata.HasLevelSourceInfo) {
            SourceMetadata.LevelSourceLineOffset += lineOffsetDelta;
        }

        if (SourceMetadata.HasOpeningMarkerSourceInfo) {
            SourceMetadata.OpeningMarkerSourceLineOffset += lineOffsetDelta;
        }

        if (SourceMetadata.HasSetextUnderlineMarkerSourceInfo) {
            SourceMetadata.SetextUnderlineMarkerSourceLineOffset += lineOffsetDelta;
        }

        if (SourceMetadata.HasTextSourceInfo) {
            SourceMetadata.TextSourceLineOffset += lineOffsetDelta;
            SourceMetadata.TextSourceEndLineOffset += lineOffsetDelta;
        }

        if (SourceMetadata.HasClosingMarkerSourceInfo) {
            SourceMetadata.ClosingMarkerSourceLineOffset += lineOffsetDelta;
        }
    }

    /// <inheritdoc />
    string IMarkdownBlock.RenderMarkdown() => new string('#', Level) + " " + EscapeClosingMarker(WithInlineBreaks(Inlines.RenderMarkdown())) + MarkdownAttributeBlockRenderer.RenderTrailing(Attributes);
    /// <inheritdoc />
    string IMarkdownBlock.RenderHtml() {
        var id = SuppressAutoIdentifier ? string.Empty : MarkdownSlug.Generate(Text, MarkdownHeadingIdentifierStyle.OfficeIMO);
        return $"<h{Level}{MarkdownHtmlAttributes.Render(Attributes, null, id)}>{Inlines.RenderHtml()}</h{Level}>";
    }

    string IContextualHtmlMarkdownBlock.RenderHtml(MarkdownBodyRenderContext context) {
        var sb = new System.Text.StringBuilder();
        AppendHtml(sb, context);
        return sb.ToString();
    }

    void IHtmlAppendableContextualMarkdownBlock.AppendHtml(StringBuilder builder, MarkdownBodyRenderContext context) =>
        AppendHtml(builder, context);

    private void AppendHtml(StringBuilder sb, MarkdownBodyRenderContext context) {
        var id = !SuppressAutoIdentifier && context.Options.AutoHeadingIdentifiers
            ? context.HeadingCatalog.GetHeadingAnchor(this)
            : string.Empty;

        sb.Append("<h").Append(Level);
        var effectiveId = !string.IsNullOrWhiteSpace(Attributes.ElementId) ? Attributes.ElementId : id;
        sb.Append(MarkdownHtmlAttributes.Render(Attributes, context.Options, id));
        sb.Append(">");
        Inlines.AppendHtml(sb);
        if (!string.IsNullOrEmpty(effectiveId) && (context.Options.IncludeAnchorLinks || context.Options.ShowAnchorIcons)) {
            var icon = HtmlTextEncoder.Encode(context.Options.AnchorIcon ?? "🔗", context.Options);
            sb.Append("<a class=\"heading-anchor\" href=\"#")
              .Append(HtmlTextEncoder.Encode(effectiveId, context.Options))
              .Append("\" data-anchor-id=\"")
              .Append(HtmlTextEncoder.Encode(effectiveId, context.Options))
              .Append("\" title=\"Copy link\" aria-label=\"Copy link\">")
              .Append(icon)
              .Append("</a>");
        }
        sb.Append("</h").Append(Level).Append('>');

        if (context.Options.BackToTopLinks && Level >= context.Options.BackToTopMinLevel) {
            var text = HtmlTextEncoder.Encode(context.Options.BackToTopText ?? "Back to top", context.Options);
            sb.Append("<div class=\"back-to-top\"><a href=\"#top\">").Append(text).Append("</a></div>");
        }
    }

    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) {
        var nodes = new List<MarkdownSyntaxNode> {
            new MarkdownSyntaxNode(
                MarkdownSyntaxKind.HeadingLevel,
                ResolveLevelSourceSpan(span),
                literal: Level.ToString(System.Globalization.CultureInfo.InvariantCulture))
        };

        nodes.Add(MarkdownBlockSyntaxBuilder.BuildInlineContainerNode(
            MarkdownSyntaxKind.HeadingText,
            Inlines,
            ResolveTextSourceSpan(span),
            Inlines.RenderMarkdown()));

        var openingMarkerSpan = GetOpeningMarkerSourceSpan(span);
        if (openingMarkerSpan.HasValue) {
            nodes.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.HeadingOpeningMarker,
                openingMarkerSpan,
                OpeningMarkerText ?? new string('#', Level)));
        }

        var setextUnderlineMarkerSpan = GetSetextUnderlineMarkerSourceSpan(span);
        if (setextUnderlineMarkerSpan.HasValue) {
            nodes.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.HeadingSetextUnderlineMarker,
                setextUnderlineMarkerSpan,
                SetextUnderlineMarkerText));
        }

        var closingMarkerSpan = GetClosingMarkerSourceSpan(span);
        if (closingMarkerSpan.HasValue) {
            nodes.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.HeadingClosingMarker,
                closingMarkerSpan,
                ClosingMarkerText ?? "#"));
        }

        return new MarkdownSyntaxNode(MarkdownSyntaxKind.Heading, span, Inlines.RenderMarkdown(), nodes, this);
    }

    // A heading is one line of Markdown, so a hard break in it is written as HTML.
    // "#" characters at the end, after a space, would be read as the closing marker.
    private static string EscapeClosingMarker(string text) {
        int markers = text.Length;
        while (markers > 0 && text[markers - 1] == '#') markers--;
        return markers < text.Length && (markers == 0 || text[markers - 1] is ' ' or '\t') ? text.Insert(markers, "\\") : text;
    }

    // A heading is one line, so a hard break becomes a tag and any other line end a space.
    private static string WithInlineBreaks(string text) {
        if (text.IndexOf('\n') < 0) return text;
        var sb = new StringBuilder(text.Length + 8);
        string[] lines = text.Split('\n');
        for (int i = 0; i < lines.Length; i++) {
            string line = i == 0 ? lines[i] : lines[i].TrimStart(' ');
            if (i == lines.Length - 1) {
                sb.Append(line);
                break;
            }

            string content = line.TrimEnd('\r');
            int backslashes = content.Length - content.TrimEnd('\\').Length;
            if (content.EndsWith("  ", StringComparison.Ordinal)) sb.Append(content.TrimEnd(' ')).Append("<br/>");
            else if (backslashes % 2 == 1) sb.Append(content, 0, content.Length - 1).Append("<br/>");
            else sb.Append(content).Append(' ');
        }

        return sb.ToString();
    }

    private static InlineSequence CreateTextInlines(string? text) {
        var inlines = new InlineSequence();
        if (!string.IsNullOrEmpty(text)) {
            inlines.Text(text!);
        }
        return inlines;
    }

    private MarkdownSourceSpan? ResolveLevelSourceSpan(MarkdownSourceSpan? span) {
        if (OpeningMarkerSourceSpan.HasValue) {
            LevelSourceSpan = OpeningMarkerSourceSpan;
            return LevelSourceSpan;
        }

        if (SetextUnderlineMarkerSourceSpan.HasValue) {
            LevelSourceSpan = SetextUnderlineMarkerSourceSpan;
            return LevelSourceSpan;
        }

        if (!span.HasValue || !span.Value.StartColumn.HasValue) {
            return LevelSourceSpan;
        }

        var value = span.Value;
        if (HasLevelSourceInfo) {
            LevelSourceSpan = new MarkdownSourceSpan(
                value.StartLine + LevelSourceLineOffset,
                LevelSourceStartColumn,
                value.StartLine + LevelSourceLineOffset,
                LevelSourceEndColumn);
            return LevelSourceSpan;
        }

        if (value.EndLine > value.StartLine && value.EndColumn.HasValue) {
            LevelSourceSpan = new MarkdownSourceSpan(value.EndLine, 1, value.EndLine, value.EndColumn.Value);
            return LevelSourceSpan;
        }

        var startColumn = value.StartColumn.Value;
        LevelSourceSpan = new MarkdownSourceSpan(value.StartLine, startColumn, value.StartLine, startColumn + Level - 1);
        return LevelSourceSpan;
    }

    private MarkdownSourceSpan? ResolveTextSourceSpan(MarkdownSourceSpan? span) {
        if (Inlines.SourceSpan.HasValue) {
            TextSourceSpan = Inlines.SourceSpan;
            return TextSourceSpan;
        }

        if (!span.HasValue || !span.Value.StartColumn.HasValue) {
            return TextSourceSpan;
        }

        var value = span.Value;
        if (HasTextSourceInfo) {
            TextSourceSpan = new MarkdownSourceSpan(
                value.StartLine + TextSourceLineOffset,
                TextSourceStartColumn,
                value.StartLine + TextSourceEndLineOffset,
                TextSourceEndColumn);
            return TextSourceSpan;
        }

        return TextSourceSpan;
    }

    private MarkdownSourceSpan? GetOpeningMarkerSourceSpan(MarkdownSourceSpan? span) {
        if (OpeningMarkerSourceSpan.HasValue) {
            return OpeningMarkerSourceSpan;
        }

        if (!HasOpeningMarkerSourceInfo || !span.HasValue || !span.Value.StartColumn.HasValue) {
            return null;
        }

        var value = span.Value;
        OpeningMarkerSourceSpan = new MarkdownSourceSpan(
            value.StartLine + OpeningMarkerSourceLineOffset,
            OpeningMarkerSourceStartColumn,
            value.StartLine + OpeningMarkerSourceLineOffset,
            OpeningMarkerSourceEndColumn);
        return OpeningMarkerSourceSpan;
    }

    private MarkdownSourceSpan? GetSetextUnderlineMarkerSourceSpan(MarkdownSourceSpan? span) {
        if (SetextUnderlineMarkerSourceSpan.HasValue) {
            return SetextUnderlineMarkerSourceSpan;
        }

        if (!HasSetextUnderlineMarkerSourceInfo || !span.HasValue || !span.Value.StartColumn.HasValue) {
            return null;
        }

        var value = span.Value;
        SetextUnderlineMarkerSourceSpan = new MarkdownSourceSpan(
            value.StartLine + SetextUnderlineMarkerSourceLineOffset,
            SetextUnderlineMarkerSourceStartColumn,
            value.StartLine + SetextUnderlineMarkerSourceLineOffset,
            SetextUnderlineMarkerSourceEndColumn);
        return SetextUnderlineMarkerSourceSpan;
    }

    private MarkdownSourceSpan? GetClosingMarkerSourceSpan(MarkdownSourceSpan? span) {
        if (ClosingMarkerSourceSpan.HasValue) {
            return ClosingMarkerSourceSpan;
        }

        if (!HasClosingMarkerSourceInfo || !span.HasValue || !span.Value.StartColumn.HasValue) {
            return null;
        }

        var value = span.Value;
        ClosingMarkerSourceSpan = new MarkdownSourceSpan(
            value.StartLine + ClosingMarkerSourceLineOffset,
            ClosingMarkerSourceStartColumn,
            value.StartLine + ClosingMarkerSourceLineOffset,
            ClosingMarkerSourceEndColumn);
        return ClosingMarkerSourceSpan;
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        _syntaxMetadata = ((HeadingBlock)captured)._syntaxMetadata;
    }

    private HeadingBlockSyntaxMetadata SyntaxMetadata =>
        SourceMetadata ??= new HeadingBlockSyntaxMetadata();

    private void SetSyntaxValue(
        MarkdownSourceSpan? value,
        Action<HeadingBlockSyntaxMetadata, MarkdownSourceSpan?> setter) {
        if (value.HasValue) {
            setter(SyntaxMetadata, value);
        } else if (SourceMetadata != null) {
            setter(SourceMetadata, null);
        }
    }

    private void SetSyntaxValue(
        string? value,
        Action<HeadingBlockSyntaxMetadata, string?> setter) {
        if (value != null) {
            setter(SyntaxMetadata, value);
        } else if (SourceMetadata != null) {
            setter(SourceMetadata, null);
        }
    }
}

internal sealed class HeadingBlockSyntaxMetadata {
    internal bool HasLevelSourceInfo;
    internal int LevelSourceLineOffset;
    internal int LevelSourceStartColumn;
    internal int LevelSourceEndColumn;
    internal bool HasOpeningMarkerSourceInfo;
    internal int OpeningMarkerSourceLineOffset;
    internal int OpeningMarkerSourceStartColumn;
    internal int OpeningMarkerSourceEndColumn;
    internal bool HasSetextUnderlineMarkerSourceInfo;
    internal int SetextUnderlineMarkerSourceLineOffset;
    internal int SetextUnderlineMarkerSourceStartColumn;
    internal int SetextUnderlineMarkerSourceEndColumn;
    internal bool HasTextSourceInfo;
    internal int TextSourceLineOffset;
    internal int TextSourceEndLineOffset;
    internal int TextSourceStartColumn;
    internal int TextSourceEndColumn;
    internal bool HasClosingMarkerSourceInfo;
    internal int ClosingMarkerSourceLineOffset;
    internal int ClosingMarkerSourceStartColumn;
    internal int ClosingMarkerSourceEndColumn;
    internal MarkdownSourceSpan? LevelSourceSpan;
    internal MarkdownSourceSpan? TextSourceSpan;
    internal MarkdownSourceSpan? OpeningMarkerSourceSpan;
    internal string? OpeningMarkerText;
    internal MarkdownSourceSpan? SetextUnderlineMarkerSourceSpan;
    internal string? SetextUnderlineMarkerText;
    internal MarkdownSourceSpan? ClosingMarkerSourceSpan;
    internal string? ClosingMarkerText;
}
