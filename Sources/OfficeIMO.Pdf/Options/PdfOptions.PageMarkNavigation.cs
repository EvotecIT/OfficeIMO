namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    /// <summary>The link targets and outline entries that stand where the page marks of anchored runs are laid out.</summary>
    internal PdfPageMarkNavigation? PageMarkNavigation { get; set; }
}

/// <summary>
/// Link targets and outline entries for text of any story, such as table cells, text boxes and headers. Each belongs to a page mark
/// (see <see cref="PdfTextRun.PageMarkPrefix"/>) and stands where the mark is laid out first. Entries can be added until the pages are laid out.
/// </summary>
internal sealed class PdfPageMarkNavigation {
    private readonly Dictionary<int, string> _destinations = new();
    private readonly HashSet<string> _names = new(StringComparer.Ordinal);
    private readonly Dictionary<int, (string Title, int Level)> _outline = new();

    /// <summary>Told once the name of each link target whose mark is on no page. Links to it are left out.</summary>
    internal Action<string>? MissingDestination { get; set; }

    internal void AddDestination(int mark, string name) {
        if (_names.Add(name)) _destinations[mark] = name;
    }

    /// <summary>Entries come in the order of their marks.</summary>
    internal void AddOutlineEntry(int mark, string title, int level) => _outline[mark] = (title, level);

    internal bool HasDestination(string name) => _names.Contains(name);

    internal bool TryGetDestination(int mark, out string? name) => _destinations.TryGetValue(mark, out name);

    internal bool TryGetOutlineEntry(int mark, out (string Title, int Level) entry) => _outline.TryGetValue(mark, out entry);
}
