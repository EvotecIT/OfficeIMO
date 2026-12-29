namespace OfficeIMO.Pdf;

internal sealed class BookmarkBlock : IPdfBlock {
    public string Name { get; }

    /// <summary>Whether the name is an anchor that the page records, rather than a destination.</summary>
    public bool IsLayoutAnchor { get; init; }

    public BookmarkBlock(string name) {
        Guard.NotNullOrWhiteSpace(name, nameof(name));
        Name = name;
    }
}
