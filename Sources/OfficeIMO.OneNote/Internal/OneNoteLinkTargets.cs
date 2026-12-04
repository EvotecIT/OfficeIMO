namespace OfficeIMO.OneNote;

/// <summary>
/// Resolves <c>onenote:</c> links to the sections and pages of one export, so converters can turn them into links
/// within the output. A link resolves by its <c>page-id</c> and <c>section-id</c> values, or by its section file name
/// and page title when the ids are not ones this export knows. Links that do not resolve are left to the caller.
/// </summary>
internal sealed class OneNoteLinkTargets {
    private const string Scheme = "onenote:";
    private readonly Dictionary<object, string> _anchors = new Dictionary<object, string>(ReferenceComparer.Instance);
    private readonly List<OneNoteSection> _sections = new List<OneNoteSection>();
    private readonly Dictionary<Guid, OneNotePage> _pagesById = new Dictionary<Guid, OneNotePage>();
    private readonly Dictionary<Guid, OneNoteSection> _sectionsById = new Dictionary<Guid, OneNoteSection>();
    private readonly Dictionary<string, string> _rewrites = new Dictionary<string, string>(StringComparer.Ordinal);
    private readonly HashSet<object> _linked = new HashSet<object>(ReferenceComparer.Instance);

    internal OneNoteLinkTargets(IEnumerable<OneNoteSection> sections) {
        int sectionNumber = 0;
        int pageNumber = 0;
        foreach (OneNoteSection section in sections) {
            if (_anchors.ContainsKey(section)) continue;
            _sections.Add(section);
            _anchors[section] = "onenote-section-" + (++sectionNumber).ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (section.Id is Guid sectionId && !_sectionsById.ContainsKey(sectionId)) _sectionsById[sectionId] = section;
            foreach (OneNotePage page in section.Pages) {
                if (page == null || _anchors.ContainsKey(page)) continue;
                _anchors[page] = "onenote-page-" + (++pageNumber).ToString(System.Globalization.CultureInfo.InvariantCulture);
                if (page.Id != null && !_pagesById.ContainsKey(page.Id.Identifier)) _pagesById[page.Id.Identifier] = page;
            }
        }
    }

    internal static OneNoteLinkTargets ForNotebook(OneNoteNotebook notebook, int maxGroupDepth) {
        var sections = new List<OneNoteSection>();
        Collect(notebook.Sections, notebook.SectionGroups, sections, 0, maxGroupDepth);
        return new OneNoteLinkTargets(sections);
    }

    /// <summary>Anchor for a section or page that a resolved link points to, or null when nothing links to it.</summary>
    internal string? AnchorFor(object target) => _linked.Contains(target) && _anchors.TryGetValue(target, out string? anchor) ? anchor : null;

    /// <summary>Returns the <c>#anchor</c> destination for a link into this export, or null to keep the link as it is.</summary>
    internal string? Resolve(string? href) {
        object? target = FindTarget(href);
        if (target == null) return null;
        _linked.Add(target);
        string destination = "#" + _anchors[target];
        _rewrites[href!] = destination;
        return destination;
    }

    /// <summary>Original link and its <c>#anchor</c> destination for every link resolved so far.</summary>
    internal IReadOnlyDictionary<string, string> Rewrites => _rewrites;

    /// <summary>Resolves every link in the export up front, so anchors exist before the headings they belong to are written.</summary>
    internal OneNoteLinkTargets ResolveAll(IEnumerable<string?> hrefs) {
        foreach (string? href in hrefs) Resolve(href);
        return this;
    }

    internal IEnumerable<string> Hyperlinks() {
        foreach (OneNoteSection section in _sections) {
            foreach (OneNotePage page in section.Pages) {
                if (page == null) continue;
                foreach (OneNoteElement element in OneNoteElementTraversal.Enumerate(page)) {
                    if (element is OneNoteParagraph paragraph) {
                        foreach (OneNoteTextRun run in paragraph.Runs) if (run?.Hyperlink != null) yield return run.Hyperlink;
                    } else if (element is OneNoteImage image && image.Hyperlink != null) {
                        yield return image.Hyperlink;
                    }
                }
            }
        }
    }

    private object? FindTarget(string? href) {
        if (string.IsNullOrWhiteSpace(href) || !href!.StartsWith(Scheme, StringComparison.OrdinalIgnoreCase)) return null;
        string rest = href.Substring(Scheme.Length);
        int hash = rest.IndexOf('#');
        string path = hash >= 0 ? rest.Substring(0, hash) : rest;
        string fragment = hash >= 0 ? rest.Substring(hash + 1) : string.Empty;
        string? title = null;
        Guid? sectionId = null;
        Guid? pageId = null;
        string[] parts = fragment.Split('&');
        for (int index = 0; index < parts.Length; index++) {
            string part = parts[index];
            int equals = part.IndexOf('=');
            if (equals < 0) {
                if (index == 0 && part.Length > 0) title = Unescape(part);
                continue;
            }
            string name = part.Substring(0, equals);
            string value = part.Substring(equals + 1);
            if (name.Equals("section-id", StringComparison.OrdinalIgnoreCase) && Guid.TryParse(value, out Guid section)) sectionId = section;
            else if (name.Equals("page-id", StringComparison.OrdinalIgnoreCase) && Guid.TryParse(value, out Guid page)) pageId = page;
        }

        if (pageId.HasValue && _pagesById.TryGetValue(pageId.Value, out OneNotePage? byId)) return byId;
        OneNoteSection? targetSection = sectionId.HasValue && _sectionsById.TryGetValue(sectionId.Value, out OneNoteSection? found)
            ? found
            : FindSectionByPath(path);
        if (targetSection == null) return null;
        if (!string.IsNullOrWhiteSpace(title)) {
            OneNotePage[] matches = targetSection.Pages.Where(page => page != null && string.Equals(page.Title?.Trim(), title!.Trim(), StringComparison.Ordinal)).ToArray();
            return matches.Length == 1 ? matches[0] : null;
        }
        return pageId.HasValue ? null : targetSection;
    }

    private OneNoteSection? FindSectionByPath(string path) {
        string trimmed = Unescape(path).TrimEnd('/', '\\');
        if (trimmed.Length == 0) return null;
        int slash = Math.Max(trimmed.LastIndexOf('/'), trimmed.LastIndexOf('\\'));
        string file = slash >= 0 ? trimmed.Substring(slash + 1) : trimmed;
        if (!file.EndsWith(".one", StringComparison.OrdinalIgnoreCase)) return null;
        string name = file.Substring(0, file.Length - 4);
        OneNoteSection[] matches = _sections.Where(section =>
            string.Equals(section.Name, name, StringComparison.OrdinalIgnoreCase) ||
            (section.SourcePath != null && string.Equals(Path.GetFileName(section.SourcePath), file, StringComparison.OrdinalIgnoreCase))).ToArray();
        return matches.Length == 1 ? matches[0] : null;
    }

    private static string Unescape(string value) {
        try {
            return Uri.UnescapeDataString(value);
        } catch (UriFormatException) {
            return value;
        }
    }

    private static void Collect(IList<OneNoteSection> sections, IList<OneNoteSectionGroup> groups, List<OneNoteSection> target, int depth, int maxDepth) {
        foreach (OneNoteSection section in sections) if (section != null) target.Add(section);
        if (depth >= maxDepth) return;
        foreach (OneNoteSectionGroup group in groups) {
            if (group != null) Collect(group.Sections, group.SectionGroups, target, depth + 1, maxDepth);
        }
    }

    private sealed class ReferenceComparer : IEqualityComparer<object> {
        internal static readonly ReferenceComparer Instance = new ReferenceComparer();
        public new bool Equals(object? x, object? y) => ReferenceEquals(x, y);
        public int GetHashCode(object obj) => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(obj);
    }
}
