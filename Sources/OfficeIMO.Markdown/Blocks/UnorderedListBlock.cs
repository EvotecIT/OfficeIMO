namespace OfficeIMO.Markdown;

/// <summary>
/// Unordered list supporting plain items and task (checklist) items.
/// </summary>
public sealed class UnorderedListBlock : MarkdownBlock, IMarkdownListBlock, ISyntaxMarkdownBlock, IHtmlAppendableMarkdownBlock {
    /// <summary>List items.</summary>
    public IList<ListItem> Items { get; } = new List<ListItem>(4);
    /// <inheritdoc />
    string IMarkdownBlock.RenderMarkdown() =>
        MarkdownListRendering.RenderMarkdown(
            Attributes,
            Items.AsReadOnlyList(),
            (item, _) => {
                char marker = GetRenderMarker(item);
                return item.IsTask
                    ? marker + " [" + (item.Checked ? "x" : " ") + "] "
                    : marker + " ";
            });
    /// <inheritdoc />
    string IMarkdownBlock.RenderHtml() =>
        RenderHtml(renderItemAttributes: false);

    internal string RenderHtml(bool renderItemAttributes) =>
        MarkdownListRendering.RenderHtml("ul", Items.AsReadOnlyList(), Attributes, string.Empty, renderItemAttributes);

    void IHtmlAppendableMarkdownBlock.AppendHtml(StringBuilder builder) =>
        MarkdownListRendering.AppendHtml(builder, "ul", Items.AsReadOnlyList(), Attributes, string.Empty, renderItemAttributes: false);

    IReadOnlyList<ListItem> IMarkdownListBlock.ListItems => Items.AsReadOnlyList();
    MarkdownSyntaxKind IMarkdownListBlock.ListSyntaxKind => MarkdownSyntaxKind.UnorderedList;
    string? IMarkdownListBlock.ListLiteral => null;
    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) =>
        MarkdownListSyntax.BuildListBlockNode(this, span);

    private static char GetRenderMarker(ListItem item) {
        if (item?.MarkerText is { Length: 1 } markerText &&
            (markerText[0] == '-' || markerText[0] == '*' || markerText[0] == '+')) {
            return markerText[0];
        }

        return MarkdownRenderContext.Options?.UnorderedListMarker ?? '-';
    }
}
