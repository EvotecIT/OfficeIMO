namespace OfficeIMO.Reader;

/// <summary>Groups content once by the page, slide, sheet or file that holds it, instead of searching all of it for each one.</summary>
internal static class ReaderContainers {
    /// <summary>
    /// Returns what holds a location. A PDF page can be selected more than once; its content carries the index of the selection,
    /// which is part of the key when <paramref name="bySelection"/> is true.
    /// </summary>
    internal static (char Kind, int Number, string? Name, int? Selection) GetKey(ReaderLocation? location, bool bySelection = false) {
        int? selection = bySelection ? location?.SourceBlockIndex : null;
        if (location == null) return default;
        if (location.PageNumber is int page) return ('p', page, null, selection);
        if (location.Slide is int slide) return ('s', slide, null, selection);
        return !string.IsNullOrWhiteSpace(location.Sheet) ? ('t', 0, location.Sheet, selection) : ('f', 0, location.Path, selection);
    }

    /// <summary>Groups the items that have a location, in their order.</summary>
    internal static ILookup<(char Kind, int Number, string? Name, int? Selection), T> Group<T>(IEnumerable<T> items,
        Func<T, ReaderLocation?> getLocation, bool bySelection = false, CancellationToken cancellationToken = default) =>
        items.Select(item => (Item: item, Location: getLocation(item))).Where(static entry => entry.Location != null).ToLookup(entry => {
            cancellationToken.ThrowIfCancellationRequested();
            return GetKey(entry.Location, bySelection);
        }, static entry => entry.Item);
}
