namespace OfficeIMO.Pdf;

/// <summary>
/// Canonical internal model shared by bulleted and numbered lists.
/// </summary>
internal abstract class PdfListBlock : IPdfBlock {
    protected PdfListBlock(
        System.Collections.Generic.IEnumerable<string> items,
        OfficeAlignment alignment,
        global::OfficeIMO.OfficeColor? color,
        PdfListStyle? style,
        string validationName) {
        Guard.NotNull(items, nameof(items));
        alignment = Guard.ParagraphAlign(alignment, nameof(alignment), validationName);

        var richItems = new System.Collections.Generic.List<PdfListItem>();
        foreach (string? item in items) {
            if (item != null) {
                richItems.Add(new PdfListItem(item));
            }
        }

        Alignment = alignment;
        Color = color;
        Style = style?.Clone();
        RichItems = richItems.AsReadOnly();
        Items = CreateTextSnapshot(richItems);
        HasCustomMarkers = false;
    }

    protected PdfListBlock(
        System.Collections.Generic.IEnumerable<PdfListItem> items,
        OfficeAlignment alignment,
        global::OfficeIMO.OfficeColor? color,
        PdfListStyle? style,
        string validationName) {
        Guard.NotNull(items, nameof(items));
        alignment = Guard.ParagraphAlign(alignment, nameof(alignment), validationName);

        var richItems = new System.Collections.Generic.List<PdfListItem>();
        bool hasCustomMarkers = false;
        foreach (PdfListItem? item in items) {
            if (item != null) {
                richItems.Add(new PdfListItem(item.Runs, item.BookmarkName, item.Marker) {
                    BookmarkAliases = item.BookmarkAliases.ToArray()
                });
                hasCustomMarkers |= item.Marker != null;
            }
        }

        Alignment = alignment;
        Color = color;
        Style = style?.Clone();
        RichItems = richItems.AsReadOnly();
        Items = CreateTextSnapshot(richItems);
        HasCustomMarkers = hasCustomMarkers;
    }

    public System.Collections.Generic.IReadOnlyList<string> Items { get; }

    public System.Collections.Generic.IReadOnlyList<PdfListItem> RichItems { get; }

    internal bool HasCustomMarkers { get; }

    public OfficeAlignment Alignment { get; }

    /// <summary>Whether markers are on the right with their text to the left.</summary>
    internal bool IsRightToLeft { get; set; }

    public global::OfficeIMO.OfficeColor? Color { get; }

    public PdfListStyle? Style { get; }

    internal abstract bool IsNumbered { get; }

    internal abstract int StartingNumber { get; }

    internal abstract double PreferredMarkerWidthFactor { get; }

    internal abstract string GetDefaultMarker(int itemIndex);

    internal string GetMarker(int itemIndex) =>
        RichItems[itemIndex].Marker ?? GetDefaultMarker(itemIndex);

    internal OfficeAlignment GetMarkerAlign(PdfListStyle? style) =>
        style?.MarkerAlignment ?? (IsNumbered != IsRightToLeft ? OfficeAlignment.Right : OfficeAlignment.Left);

    private static System.Collections.ObjectModel.ReadOnlyCollection<string> CreateTextSnapshot(
        System.Collections.Generic.List<PdfListItem> items) {
        var text = new System.Collections.Generic.List<string>(items.Count);
        for (int index = 0; index < items.Count; index++) {
            text.Add(items[index].Text);
        }

        return text.AsReadOnly();
    }
}
