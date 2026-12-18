namespace OfficeIMO.Markdown;

/// <summary>
/// Builder for unordered lists.
/// </summary>
public sealed class MarkdownUnorderedListBuilder {
    private readonly UnorderedListBlock _ul = new UnorderedListBlock();
    /// <summary>Adds a plain text item.</summary>
    public MarkdownUnorderedListBuilder Item(string text) { _ul.ItemList.Add(ListItem.Text(text)); return this; }
    /// <summary>Adds a hyperlink item.</summary>
    public MarkdownUnorderedListBuilder ItemLink(string text, string url, string? title = null) { _ul.ItemList.Add(ListItem.Link(text, url, title)); return this; }
    /// <summary>Adds a task (checklist) item.</summary>
    public MarkdownUnorderedListBuilder ItemTask(string text, bool done = false) { _ul.ItemList.Add(ListItem.Task(text, done)); return this; }
    /// <summary>Adds multiple items from a sequence of values using <c>ToString()</c>.</summary>
    public MarkdownUnorderedListBuilder Items(System.Collections.Generic.IEnumerable<string> items) { foreach (var i in items) _ul.ItemList.Add(ListItem.Text(i)); return this; }
    /// <summary>Adds multiple items using a selector to format each element.</summary>
    public MarkdownUnorderedListBuilder Items<T>(System.Collections.Generic.IEnumerable<T> items, System.Func<T, string>? selector = null) {
        selector ??= (x => x?.ToString() ?? string.Empty);
        foreach (var i in items) _ul.ItemList.Add(ListItem.Text(selector(i)));
        return this;
    }
    internal UnorderedListBlock Build() => _ul;
}
