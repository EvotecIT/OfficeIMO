namespace OfficeIMO.OneNote;

/// <summary>
/// Resolves <c>onenote:</c> links to the sections and pages of one export, so converters can turn them into links
/// within the output. A link resolves by its <c>page-id</c> and <c>section-id</c> values, or by its section file name
/// and page title when the ids are not ones this export knows. A link with an absolute path resolves by file name only
/// to a section read from that path. Links that do not resolve are left to the caller. Conflict pages the export
/// includes are link targets too, and links on included conflict and version pages are resolved like the others.
/// </summary>
internal sealed class OneNoteLinkTargets {
    private const string Scheme = "onenote:";
    private readonly Dictionary<object, string> _anchors = new Dictionary<object, string>(ReferenceComparer.Instance);
    private readonly List<OneNoteSection> _sections = new List<OneNoteSection>();
    private readonly Dictionary<Guid, OneNotePage> _pagesById = new Dictionary<Guid, OneNotePage>();
    private readonly Dictionary<Guid, OneNoteSection> _sectionsById = new Dictionary<Guid, OneNoteSection>();
    private readonly Dictionary<string, string> _rewrites = new Dictionary<string, string>(StringComparer.Ordinal);
    private readonly HashSet<object> _linked = new HashSet<object>(ReferenceComparer.Instance);
    private readonly Dictionary<OneNoteSection, List<OneNotePage>> _conflictPages = new Dictionary<OneNoteSection, List<OneNotePage>>(ReferenceComparer.Instance);
    private readonly bool _includeConflictPages;
    private readonly bool _includeVersionHistory;
    private readonly int _maxRelationshipDepth;
    private int _pageNumber;

    /// <param name="sections">The sections in the export.</param>
    /// <param name="includeConflictPages">The export writes conflict pages, so they are link targets and their links are resolved.</param>
    /// <param name="includeVersionHistory">The export writes version pages, so their links are resolved.</param>
    /// <param name="maxRelationshipDepth">How deep the export follows conflict and version pages, the current page being depth 0.</param>
    internal OneNoteLinkTargets(IEnumerable<OneNoteSection> sections, bool includeConflictPages = false, bool includeVersionHistory = false,
        int maxRelationshipDepth = int.MaxValue) {
        _includeConflictPages = includeConflictPages;
        _includeVersionHistory = includeVersionHistory;
        _maxRelationshipDepth = maxRelationshipDepth;
        int sectionNumber = 0;
        foreach (OneNoteSection section in sections) {
            if (_anchors.ContainsKey(section)) continue;
            _sections.Add(section);
            _anchors[section] = "onenote-section-" + (++sectionNumber).ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (section.Id is Guid sectionId && !_sectionsById.ContainsKey(sectionId)) _sectionsById[sectionId] = section;
            foreach (OneNotePage page in section.Pages) Register(page);
            var conflicts = new List<OneNotePage>();
            foreach (OneNotePage page in section.Pages) if (page != null) CollectConflicts(page, conflicts, 0);
            foreach (OneNotePage conflict in conflicts) Register(conflict);
            _conflictPages[section] = conflicts;
        }
    }

    internal static OneNoteLinkTargets ForNotebook(OneNoteNotebook notebook, int maxGroupDepth, bool includeConflictPages = false,
        bool includeVersionHistory = false, int maxRelationshipDepth = int.MaxValue) {
        var sections = new List<OneNoteSection>();
        Collect(notebook.Sections, notebook.SectionGroups, sections, 0, maxGroupDepth);
        return new OneNoteLinkTargets(sections, includeConflictPages, includeVersionHistory, maxRelationshipDepth);
    }

    private void Register(OneNotePage? page) {
        if (page == null || _anchors.ContainsKey(page)) return;
        _anchors[page] = "onenote-page-" + (++_pageNumber).ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (page.Id != null && !_pagesById.ContainsKey(page.Id.Identifier)) _pagesById[page.Id.Identifier] = page;
        if (page.PreservationIds.HyperlinkId is Guid hyperlinkId && !_pagesById.ContainsKey(hyperlinkId)) _pagesById[hyperlinkId] = page;
    }

    /// <summary>The conflict pages the export writes under <paramref name="page"/>, following its related pages as the export does.</summary>
    private void CollectConflicts(OneNotePage page, List<OneNotePage> target, int depth) {
        foreach (OneNotePage related in Related(page, depth)) {
            if (page.ConflictPages.Contains(related)) target.Add(related);
            CollectConflicts(related, target, depth + 1);
        }
    }

    /// <summary>Conflict and version pages the export writes under a page at <paramref name="depth"/>.</summary>
    private IEnumerable<OneNotePage> Related(OneNotePage page, int depth) {
        if (depth + 1 >= _maxRelationshipDepth) yield break;
        if (_includeConflictPages) foreach (OneNotePage conflict in page.ConflictPages) if (conflict != null) yield return conflict;
        if (_includeVersionHistory) foreach (OneNotePage version in page.VersionHistory) if (version != null) yield return version;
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
                foreach (string href in Hyperlinks(page, 0)) yield return href;
            }
        }
    }

    private IEnumerable<string> Hyperlinks(OneNotePage page, int depth) {
        foreach (OneNoteElement element in OneNoteElementTraversal.Enumerate(page)) {
            if (element is OneNoteParagraph paragraph) {
                foreach (OneNoteTextRun run in paragraph.Runs) if (run?.Hyperlink != null) yield return run.Hyperlink;
            } else if (element is OneNoteImage image && image.Hyperlink != null) {
                yield return image.Hyperlink;
            }
        }
        foreach (OneNotePage related in Related(page, depth)) {
            foreach (string href in Hyperlinks(related, depth + 1)) yield return href;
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
            // Current pages first: a conflict copy usually shares its page's title.
            OneNotePage? match = UniqueTitle(targetSection.Pages, title!);
            if (match == null && !targetSection.Pages.Any(page => TitleEquals(page, title!)) &&
                _conflictPages.TryGetValue(targetSection, out List<OneNotePage>? conflicts)) {
                match = UniqueTitle(conflicts, title!);
            }
            return match;
        }
        return pageId.HasValue ? null : targetSection;
    }

    private static OneNotePage? UniqueTitle(IEnumerable<OneNotePage> pages, string title) {
        OneNotePage[] matches = pages.Where(page => TitleEquals(page, title)).ToArray();
        return matches.Length == 1 ? matches[0] : null;
    }

    private static bool TitleEquals(OneNotePage? page, string title) =>
        page != null && string.Equals(page.Title?.Trim(), title.Trim(), StringComparison.Ordinal);

    private OneNoteSection? FindSectionByPath(string path) {
        string trimmed = Unescape(path).TrimEnd('/', '\\');
        if (trimmed.Length == 0) return null;
        int slash = Math.Max(trimmed.LastIndexOf('/'), trimmed.LastIndexOf('\\'));
        string file = slash >= 0 ? trimmed.Substring(slash + 1) : trimmed;
        if (!file.EndsWith(".one", StringComparison.OrdinalIgnoreCase)) return null;
        if (IsAbsolute(trimmed)) {
            // A path to another notebook can share a section name with this export, so it must name the section's own file.
            OneNoteSection[] byPath = _sections.Where(section => section.SourcePath != null && SamePath(section.SourcePath, trimmed)).ToArray();
            return byPath.Length == 1 ? byPath[0] : null;
        }
        string name = file.Substring(0, file.Length - 4);
        OneNoteSection[] matches = _sections.Where(section =>
            string.Equals(section.Name, name, StringComparison.OrdinalIgnoreCase) ||
            (section.SourcePath != null && string.Equals(Path.GetFileName(section.SourcePath), file, StringComparison.OrdinalIgnoreCase))).ToArray();
        return matches.Length == 1 ? matches[0] : null;
    }

    private static bool IsAbsolute(string path) =>
        path.IndexOf("://", StringComparison.Ordinal) > 0 || path.StartsWith("/", StringComparison.Ordinal) ||
        path.StartsWith("\\", StringComparison.Ordinal) || (path.Length >= 3 && path[1] == ':' && (path[2] == '\\' || path[2] == '/'));

    private static bool SamePath(string sourcePath, string linkPath) {
        string link = linkPath.StartsWith("file:", StringComparison.OrdinalIgnoreCase) && Uri.TryCreate(linkPath, UriKind.Absolute, out Uri? uri)
            ? uri.LocalPath
            : linkPath;
        return string.Equals(Normalize(sourcePath), Normalize(link), StringComparison.OrdinalIgnoreCase);
    }

    private static string Normalize(string path) => path.Replace('\\', '/').TrimEnd('/');

    private static string Unescape(string value) {
        try {
            return Uri.UnescapeDataString(value);
        } catch (UriFormatException) {
            return value;
        }
    }

    private static void Collect(IReadOnlyList<OneNoteSection> sections, IReadOnlyList<OneNoteSectionGroup> groups, List<OneNoteSection> target, int depth, int maxDepth) {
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
