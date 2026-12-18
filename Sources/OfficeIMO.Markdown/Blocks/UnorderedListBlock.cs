namespace OfficeIMO.Markdown;

/// <summary>
/// Unordered list supporting plain items and task (checklist) items.
/// </summary>
public sealed class UnorderedListBlock : MarkdownBlock, IMarkdownListBlock, ISyntaxMarkdownBlock, IHtmlAppendableMarkdownBlock {
    /// <summary>List items. Use <see cref="AddItem"/> and <see cref="RemoveItem"/> to change them.</summary>
    public IReadOnlyList<ListItem> Items => ItemList;
    internal List<ListItem> ItemList { get; } = new List<ListItem>(4);

    /// <summary>Creates a list, optionally with its items.</summary>
    public UnorderedListBlock(IEnumerable<ListItem>? items = null) {
        if (items == null) {
            return;
        }

        foreach (ListItem item in items) {
            AddItem(item);
        }
    }

    /// <summary>Adds an item to the end of the list, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added item.</returns>
    public ListItem AddItem(ListItem item, int? index = null) => ItemList.AddChild(item, index);

    /// <summary>Removes an item from the list.</summary>
    /// <returns><c>true</c> when the item was part of the list.</returns>
    public bool RemoveItem(ListItem item) => ItemList.Remove(item);
    /// <inheritdoc />
    string IMarkdownBlock.RenderMarkdown() =>
        MarkdownListRendering.RenderMarkdown(
            Attributes,
            Items,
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
        MarkdownListRendering.RenderHtml("ul", Items, Attributes, string.Empty, renderItemAttributes);

    void IHtmlAppendableMarkdownBlock.AppendHtml(StringBuilder builder) =>
        MarkdownListRendering.AppendHtml(builder, "ul", Items, Attributes, string.Empty, renderItemAttributes: false);

    IReadOnlyList<ListItem> IMarkdownListBlock.ListItems => Items;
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
