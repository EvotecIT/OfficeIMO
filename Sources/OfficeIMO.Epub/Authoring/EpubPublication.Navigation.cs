namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    private static readonly XNamespace Ncx = "http://www.daisy.org/z3986/2005/ncx/";

    /// <summary>Replaces TOC entries and optionally page-list/landmark entries while retaining unrelated navigation XML.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetNavigation(IEnumerable<EpubNavigationEntry> tableOfContents,
        IEnumerable<EpubNavigationEntry>? pageList = null, IEnumerable<EpubNavigationEntry>? landmarks = null) {
        ArgumentNullException.ThrowIfNull(tableOfContents);
        UpdateNavigation(tableOfContents.ToArray(), pageList, landmarks);
    }

    internal void SetManuscriptPageList(IEnumerable<EpubNavigationEntry> pageList) => UpdateNavigation(null, pageList, null);

    private void UpdateNavigation(EpubNavigationEntry[]? toc, IEnumerable<EpubNavigationEntry>? pageList,
        IEnumerable<EpubNavigationEntry>? landmarks) {
        if (toc is { Length: 0 }) throw new InvalidDataException("A nonempty table of contents is required.");
        if (toc == null && PackageVersion != "3.0") throw new InvalidOperationException("Updating the page list alone requires EPUB 3.");
        EpubNavigationEntry[]? pages = pageList?.ToArray();
        EpubNavigationEntry[]? guide = landmarks?.ToArray();
        if (PackageVersion == "3.0" && guide != null) ValidateLandmarkTypes(guide, 0);
        if (PackageVersion == "2.0" && (pages?.Any(node => node.Children.Count != 0) == true || guide?.Any(node => node.Children.Count != 0) == true))
            throw new NotSupportedException("EPUB 2 page-list and guide entries must be flat; nested entries cannot be retained in these sections.");
        string path = NavigationPath();
        XDocument navigation = ParseXml(_entries[path], _maximumEntryBytes);
        ValidateNavigationRoot(navigation);
        XElement? newGuide = null;
        if (PackageVersion == "3.0") {
            XElement body = navigation.Root?.Element(Html + "body") ?? throw new InvalidDataException("Navigation has no XHTML body.");
            string linkOwner = HtmlContentLinkOwner(navigation, path);
            if (toc != null) SetHtmlNavigation(body, "toc", "Contents", toc, linkOwner);
            if (pages != null) SetHtmlNavigation(body, "page-list", "Pages", pages, linkOwner);
            if (guide != null) SetHtmlNavigation(body, "landmarks", "Landmarks", guide, linkOwner);
        } else {
            XElement root = navigation.Root ?? throw new InvalidDataException("NCX has no root.");
            XElement map = root.Element(Ncx + "navMap") ?? throw new InvalidDataException("NCX has no navMap.");
            HashSet<string> ids = NavigationIds(navigation);
            int order = 0;
            ReplaceNavigationChildren(map, Ncx + "navPoint", BuildNcxNodes(toc!, path, 0, ref order, ids));
            XElement? depth = root.Element(Ncx + "head")?.Elements(Ncx + "meta").FirstOrDefault(item => (string?)item.Attribute("name") == "dtb:depth");
            depth?.SetAttributeValue("content", NavigationDepth(toc!).ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (pages != null) {
                XElement? old = root.Element(Ncx + "pageList");
                if (pages.Length == 0) {
                    // An NCX pageList requires page targets, so an empty retained
                    // header/extension shell cannot be represented without loss.
                    if (old != null && (old.HasAttributes || old.Elements().Any(child => child.Name != Ncx + "pageTarget")))
                        throw new NotSupportedException("Clearing retained NCX page-list headers or extensions requires explicit content XML editing.");
                    old?.Remove();
                }
                else {
                    XElement list = old ?? new XElement(Ncx + "pageList", new XElement(Ncx + "navLabel", new XElement(Ncx + "text", "Pages")));
                    ReplaceNavigationChildren(list, Ncx + "pageTarget", pages.Select((page, index) => new XElement(Ncx + "pageTarget", new XAttribute("id", AllocateNavigationId(ids, "page-", index + 1)),
                        new XAttribute("playOrder", order + index + 1),
                        new XAttribute("type", page.SemanticType ?? "normal"), new XAttribute("value", index + 1),
                        new XElement(Ncx + "navLabel", new XElement(Ncx + "text", page.Label)),
                        new XElement(Ncx + "content", new XAttribute("src", NavigationHref(path, page))))));
                    if (old == null) map.AddAfterSelf(list);
                }
                foreach (string name in new[] { "dtb:totalPageCount", "dtb:maxPageNumber" }) {
                    XElement? count = root.Element(Ncx + "head")?.Elements(Ncx + "meta").FirstOrDefault(meta => (string?)meta.Attribute("name") == name);
                    count?.SetAttributeValue("content", pages.Length.ToString(System.Globalization.CultureInfo.InvariantCulture));
                }
            }
            NormalizeNcxPlayOrder(navigation, path);
            if (guide != null) {
                if (guide.Length != 0 || Root.Element(Opf + "guide") != null) {
                    newGuide = Root.Element(Opf + "guide") is XElement retained ? new XElement(retained) : new XElement(Opf + "guide");
                    ReplaceNavigationChildren(newGuide, Opf + "reference", guide.Select(item => new XElement(Opf + "reference",
                        new XAttribute("type", item.SemanticType ?? "text"), new XAttribute("title", item.Label),
                        new XAttribute("href", NavigationHref(PackagePath, item)))));
                    if (!newGuide.HasAttributes && !newGuide.Nodes().Any()) newGuide = null;
                }
            }
        }
        byte[] payload = SerializeXml(navigation, _maximumEntryBytes);
        if (_encryption.Any(encryption => encryption.Path == path)) throw new NotSupportedException("Encrypted navigation cannot be edited.");
        if (payload.LongLength > _maximumEntryBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, "MaxEntryBytes", _maximumEntryBytes, message: "Navigation exceeds the retained entry-byte limit.");
        long delta = payload.LongLength - _entries[path].LongLength;
        if (PackageVersion == "2.0" && guide != null) {
            EditPackageElement(Root, proposed => {
                XElement? old = proposed.Element(Opf + "guide");
                if (old != null && newGuide != null) old.ReplaceWith(new XElement(newGuide));
                else if (old != null) old.Remove();
                else if (newGuide != null) proposed.Add(new XElement(newGuide));
            }, delta);
        } else EnsurePackageBudget(_package, delta);
        _entries[path] = payload;
        _retainedBytes += delta;
        MarkChanged();
    }

    private void InitializeNavigation() {
        if (PackageVersion == "3.0") {
            var navigation = new XDocument(new XElement(Html + "html", new XAttribute(XNamespace.Xml + "lang", Language),
                new XAttribute(XNamespace.Xmlns + "epub", Ops.NamespaceName),
                new XElement(Html + "head", new XElement(Html + "title", "Contents")),
                new XElement(Html + "body", new XElement(Html + "nav", new XAttribute(Ops + "type", "toc"), new XAttribute("role", "doc-toc"),
                    new XElement(Html + "h1", "Contents"), new XElement(Html + "ol")))));
            AddResource("navigation", "EPUB/nav.xhtml", "application/xhtml+xml", SerializeXml(navigation, _maximumEntryBytes), "nav");
        } else {
            var navigation = new XDocument(new XElement(Ncx + "ncx", new XAttribute("version", "2005-1"),
                new XElement(Ncx + "head", new XElement(Ncx + "meta", new XAttribute("name", "dtb:uid"), new XAttribute("content", Identifier)),
                    new XElement(Ncx + "meta", new XAttribute("name", "dtb:depth"), new XAttribute("content", "1")),
                    new XElement(Ncx + "meta", new XAttribute("name", "dtb:totalPageCount"), new XAttribute("content", "0")),
                    new XElement(Ncx + "meta", new XAttribute("name", "dtb:maxPageNumber"), new XAttribute("content", "0"))),
                new XElement(Ncx + "docTitle", new XElement(Ncx + "text", Title)), new XElement(Ncx + "navMap")));
            AddResource("navigation", "EPUB/toc.ncx", "application/x-dtbncx+xml", SerializeXml(navigation, _maximumEntryBytes));
            EditPackageElement(RequireSection("spine"), proposed => proposed.SetAttributeValue("toc", "navigation"));
        }
    }
    private string NavigationPath() => NavigationPath(Root, _entries);

    private string NavigationPath(XElement root, IReadOnlyDictionary<string, byte[]> entries) {
        IEnumerable<EpubManifestItem> manifest = root == Root ? LiveManifest.Items :
            root.Element(Opf + "manifest")!.Elements(Opf + "item").Select(element => new EpubManifestItem(element, PackagePath));
        EpubManifestItem? item = PackageVersion == "3.0" ? (root == Root ? LiveManifest.NavigationItems : manifest.Where(resource => HasToken(resource.Properties, "nav"))).SingleOrDefault() :
            manifest.SingleOrDefault(resource => resource.Id == (string?)root.Element(Opf + "spine")!.Attribute("toc"));
        if (item == null) throw new InvalidDataException("Package has no declared navigation resource.");
        string expected = PackageVersion == "3.0" ? "application/xhtml+xml" : "application/x-dtbncx+xml";
        if (!HasMediaType(item.MediaType, expected)) throw new InvalidDataException("Navigation resource must declare " + expected + ".");
        string path = RequireLocalPath(item);
        if (!entries.ContainsKey(path)) throw new InvalidDataException("Navigation resource is missing.");
        return path;
    }
    // AddChapter keeps the navigation it last wrote, with its TOC list and the byte offset of that
    // list's end tag, so appending a chapter neither parses nor re-serializes the whole table of contents.
    // The cache is reused only while the retained payload is that exact array.
    private sealed class AppendedNavigation {
        internal AppendedNavigation(byte[] bytes, XDocument document, XElement? list, int listEnd) {
            Bytes = bytes; Document = document; List = list; ListEnd = listEnd;
        }
        internal byte[] Bytes { get; }
        internal XDocument Document { get; }
        internal XElement? List { get; }
        internal int ListEnd { get; }
    }

    private AppendedNavigation? _appendedNavigation;
    private static readonly byte[] NavigationMarker = Encoding.ASCII.GetBytes("<!--officeimo-toc-" + Guid.NewGuid().ToString("N") + "-->");

    private byte[] PrepareAppendedNavigation(EpubNavigationEntry entry, string pendingPath, out AppendedNavigation appended) {
        string path = NavigationPath();
        byte[] current = _entries[path];
        AppendedNavigation? cached = _appendedNavigation != null && ReferenceEquals(_appendedNavigation.Bytes, current) ? _appendedNavigation : null;
        _appendedNavigation = null;
        XDocument navigation = cached?.Document ?? ParseXml(current, _maximumEntryBytes);
        ValidateNavigationRoot(navigation);
        if (PackageVersion != "3.0") {
            XElement map = navigation.Root?.Element(Ncx + "navMap") ?? throw new InvalidDataException("NCX navMap is missing.");
            int order = map.Descendants(Ncx + "navPoint").Count();
            map.Add(BuildNcxNodes(new[] { entry }, path, 0, ref order, NavigationIds(navigation), pendingPath));
            NormalizeNcxPlayOrder(navigation, path);
            byte[] ncx = SerializeXml(navigation, _maximumEntryBytes);
            appended = new AppendedNavigation(ncx, navigation, null, -1);
            return ncx;
        }
        XElement list = cached?.List ?? (navigation.Descendants(Html + "nav").Single(element => HasToken((string?)element.Attribute(Ops + "type"), "toc"))
            .Element(Html + "ol") ?? throw new InvalidDataException("TOC list is missing."));
        bool hadItems = list.LastNode != null;
        XNode[] nodes = BuildHtmlNodes(new[] { entry }, HtmlContentLinkOwner(navigation, path), 0, pendingPath).Cast<XNode>().ToArray();
        list.Add(nodes);
        if (cached != null && cached.ListEnd >= 0 && hadItems && SerializeInListScope(list, nodes) is byte[] fragment) {
            // The new entry is the list's last child, so its bytes go just before the list's end tag.
            if (current.LongLength + fragment.LongLength > _maximumEntryBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, "MaxEntryBytes", _maximumEntryBytes, message: "Navigation exceeds the retained entry-byte limit.");
            byte[] spliced = new byte[current.Length + fragment.Length];
            Buffer.BlockCopy(current, 0, spliced, 0, cached.ListEnd);
            Buffer.BlockCopy(fragment, 0, spliced, cached.ListEnd, fragment.Length);
            Buffer.BlockCopy(current, cached.ListEnd, spliced, cached.ListEnd + fragment.Length, current.Length - cached.ListEnd);
            appended = new AppendedNavigation(spliced, navigation, list, cached.ListEnd + fragment.Length);
            return spliced;
        }
        // Serialize once with a marker comment before the list's end tag to learn where later entries go.
        var marker = new XComment(Encoding.ASCII.GetString(NavigationMarker, 4, NavigationMarker.Length - 7));
        list.Add(marker);
        byte[] marked;
        try { marked = SerializeXml(navigation, _maximumEntryBytes + NavigationMarker.Length); } finally { marker.Remove(); }
        int listEnd = IndexOf(marked, NavigationMarker, 0);
        if (listEnd < 0 || IndexOf(marked, NavigationMarker, listEnd + 1) >= 0) {
            byte[] plain = SerializeXml(navigation, _maximumEntryBytes);
            appended = new AppendedNavigation(plain, navigation, list, -1);
            return plain;
        }
        byte[] bytes = new byte[marked.Length - NavigationMarker.Length];
        Buffer.BlockCopy(marked, 0, bytes, 0, listEnd);
        Buffer.BlockCopy(marked, listEnd + NavigationMarker.Length, bytes, listEnd, bytes.Length - listEnd);
        if (bytes.LongLength > _maximumEntryBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, "MaxEntryBytes", _maximumEntryBytes, message: "Navigation exceeds the retained entry-byte limit.");
        appended = new AppendedNavigation(bytes, navigation, list, listEnd);
        return bytes;
    }

    // Serializes nodes as they appear inside the list, using the namespace declarations in scope there.
    // Returns null when that scope is ambiguous or the nodes need a declaration of their own, because the
    // document's serializer could then choose a different prefix than a standalone one.
    private static byte[]? SerializeInListScope(XElement list, IReadOnlyList<XNode> nodes) {
        var scope = new XElement(list.Name);
        foreach (XElement ancestor in list.AncestorsAndSelf())
            foreach (XAttribute declaration in ancestor.Attributes().Where(attribute => attribute.IsNamespaceDeclaration))
                if (scope.Attribute(declaration.Name) == null) scope.Add(new XAttribute(declaration));
        // With two prefixes bound to one namespace the document uses the nearer binding, which a flattened
        // scope can't reproduce, so those lists are serialized in full.
        if (scope.Attributes().GroupBy(declaration => declaration.Value, StringComparer.Ordinal).Any(group => group.Count() > 1)) return null;
        string text = Encoding.ASCII.GetString(NavigationMarker, 4, NavigationMarker.Length - 7);
        scope.Add(new XComment(text));
        foreach (XNode node in nodes) scope.Add(node is XElement element ? new XElement(element) : node is XText value ? new XText(value) : (object)node.ToString());
        scope.Add(new XComment(text));
        byte[] wrapped = SerializeXml(new XDocument(scope));
        int start = IndexOf(wrapped, NavigationMarker, 0);
        int end = start < 0 ? -1 : IndexOf(wrapped, NavigationMarker, start + NavigationMarker.Length);
        if (start < 0 || end < 0) return null;
        start += NavigationMarker.Length;
        byte[] fragment = new byte[end - start];
        Buffer.BlockCopy(wrapped, start, fragment, 0, fragment.Length);
        return IndexOf(fragment, Encoding.ASCII.GetBytes("xmlns"), 0) >= 0 ? null : fragment;
    }

    private static int IndexOf(byte[] data, byte[] pattern, int start) {
        for (int index = start; index <= data.Length - pattern.Length; index++) {
            int offset = 0;
            while (offset < pattern.Length && data[index + offset] == pattern[offset]) offset++;
            if (offset == pattern.Length) return index;
        }
        return -1;
    }
    private void ValidateNavigationRoot(XDocument navigation) {
        if (navigation.Root?.Name != (PackageVersion == "3.0" ? Html + "html" : Ncx + "ncx"))
            throw new InvalidDataException("Navigation root does not match the package generation.");
    }
    private static string HtmlContentLinkOwner(XDocument navigation, string path) {
        string? baseHref = navigation.Root?.Element(Html + "head")?.Elements(Html + "base")
            .Select(element => (string?)element.Attribute("href")).FirstOrDefault(value => value != null);
        if (string.IsNullOrWhiteSpace(baseHref)) return path;
        EpubReference directory = EpubReference.Resolve(path, baseHref, ".");
        if (directory.Kind == EpubReferenceKind.External)
            throw new NotSupportedException("Container links cannot be generated under an external HTML base URL.");
        if (directory.Kind != EpubReferenceKind.Container || directory.ContainerPath == null)
            throw new InvalidDataException("Content has an invalid HTML base URL.");
        // Use the shared resolver to determine the effective directory, including
        // directory/file bases and encoded paths, before computing relative links.
        return directory.ContainerPath.Length == 0 ? string.Empty : directory.ContainerPath + "/";
    }
    private void SetHtmlNavigation(XElement body, string type, string heading, EpubNavigationEntry[] nodes, string path) {
        XElement? nav = body.Descendants(Html + "nav").FirstOrDefault(element => HasToken((string?)element.Attribute(Ops + "type"), type));
        if (nodes.Length == 0 && type != "toc") {
            if (nav != null) {
                // Clearing an optional section retains extension attributes/children;
                // removing its semantic type makes the remaining shell ordinary XHTML.
                nav.SetAttributeValue(Ops + "type", NormalizeProperties(string.Join(" ", Tokens((string?)nav.Attribute(Ops + "type")).Where(token => token != type))));
                XElement? list = nav.Element(Html + "ol");
                if (list != null) ReplaceNavigationChildren(list, Html + "li", Array.Empty<XElement>());
            }
            return;
        }
        if (nav == null) {
            nav = new XElement(Html + "nav", new XAttribute(Ops + "type", type), new XElement(Html + "h1", heading));
            body.Add(nav);
        }
        if (type == "toc" && nav.Attribute("role") == null) nav.SetAttributeValue("role", "doc-toc");
        if (type == "page-list" && nav.Attribute("role") == null) nav.SetAttributeValue("role", "doc-pagelist");
        XElement? old = nav.Element(Html + "ol");
        if (old != null) ReplaceNavigationChildren(old, Html + "li", BuildHtmlNodes(nodes, path, 0));
        else nav.Add(new XElement(Html + "ol", BuildHtmlNodes(nodes, path, 0)));
    }
    private IEnumerable<XElement> BuildHtmlNodes(IEnumerable<EpubNavigationEntry> nodes, string path, int depth, string? pendingPath = null) {
        if (depth > 64) throw new InvalidDataException("Navigation depth exceeds 64.");
        foreach (EpubNavigationEntry node in nodes) {
            var anchor = new XElement(Html + "a", new XAttribute("href", NavigationHref(path, node, pendingPath)), node.Label);
            anchor.SetAttributeValue(Ops + "type", node.SemanticType);
            yield return new XElement(Html + "li", anchor, node.Children.Count == 0 ? null :
                new XElement(Html + "ol", BuildHtmlNodes(node.Children, path, depth + 1, pendingPath)));
        }
    }
    private IEnumerable<XElement> BuildNcxNodes(IEnumerable<EpubNavigationEntry> nodes, string path, int depth, ref int order, HashSet<string> ids, string? pendingPath = null) {
        if (depth > 64) throw new InvalidDataException("Navigation depth exceeds 64.");
        var result = new List<XElement>();
        foreach (EpubNavigationEntry node in nodes) {
            int current = ++order;
            result.Add(new XElement(Ncx + "navPoint", new XAttribute("id", AllocateNavigationId(ids, "nav-", current)), new XAttribute("playOrder", current),
                new XElement(Ncx + "navLabel", new XElement(Ncx + "text", node.Label)),
                new XElement(Ncx + "content", new XAttribute("src", NavigationHref(path, node, pendingPath))),
                BuildNcxNodes(node.Children, path, depth + 1, ref order, ids, pendingPath)));
        }
        return result;
    }
    private string NavigationHref(string owner, EpubNavigationEntry node, string? pendingPath = null) {
        RequireText(node.Label, nameof(node.Label));
        EpubReference target = EpubReference.Resolve("package.opf", "/" + node.Target);
        if (target.Kind != EpubReferenceKind.Container || target.ContainerPath == null || (!_entries.ContainsKey(target.ContainerPath) && target.ContainerPath != pendingPath))
            throw new InvalidDataException("Navigation target must be a retained container resource: " + node.Target);
        if (target.ContainerPath != pendingPath)
            RequireSpineTarget(target, SpineTargetPaths(LiveManifest.Items, Spine.Select(item => item.ManifestId)));
        return RelativeHref(owner, target.ContainerPath) + (target.Query == null ? string.Empty : "?" + target.Query) +
            (target.Fragment == null ? string.Empty : "#" + Uri.EscapeDataString(target.Fragment));
    }
    private static void ValidateLandmarkTypes(IEnumerable<EpubNavigationEntry> nodes, int depth) {
        if (depth > 64) throw new InvalidDataException("Navigation depth exceeds 64.");
        foreach (EpubNavigationEntry node in nodes) {
            if (string.IsNullOrWhiteSpace(node.SemanticType)) throw new InvalidDataException("Every landmark link requires a semantic type.");
            ValidateLandmarkTypes(node.Children, depth + 1);
        }
    }

    // Container paths of manifest declarations that have a reading position.
    private static HashSet<string?> SpineTargetPaths(IEnumerable<EpubManifestItem> manifest, IEnumerable<string> spineIds) {
        var ids = new HashSet<string>(spineIds, StringComparer.Ordinal);
        return new HashSet<string?>(manifest.Where(item => ids.Contains(item.Id)).Select(item => item.Reference.ContainerPath), StringComparer.Ordinal);
    }

    private static void RequireSpineTarget(EpubReference target, HashSet<string?> spinePaths, bool requireContainer = false) {
        if (target.Kind != EpubReferenceKind.Container) {
            if (requireContainer) throw new InvalidDataException("Navigation must target container content: " + target.Original);
            return;
        }
        if (!spinePaths.Contains(target.ContainerPath))
            throw new InvalidDataException("Navigation content target must be declared in the manifest and spine: " + target.Original);
    }
    private static int NavigationDepth(IEnumerable<EpubNavigationEntry> nodes) =>
        nodes.Any() ? 1 + nodes.Max(node => NavigationDepth(node.Children)) : 0;

    private static HashSet<string> NavigationIds(XDocument document) => new HashSet<string>(document.Descendants().Attributes()
        .Where(attribute => attribute.Name == "id" || attribute.Name == XNamespace.Xml + "id").Select(attribute => attribute.Value), StringComparer.Ordinal);

    private static string AllocateNavigationId(HashSet<string> ids, string prefix, int start) {
        string candidate;
        do { candidate = prefix + start++.ToString(System.Globalization.CultureInfo.InvariantCulture); } while (!ids.Add(candidate));
        return candidate;
    }

    private static void ReplaceNavigationChildren(XElement parent, XName ownedName, IEnumerable<XElement> replacements) {
        XElement[] added = replacements.ToArray();
        XElement[] old = parent.Elements(ownedName).ToArray();
        if (old.Length == 0) parent.Add(added); else old[0].AddBeforeSelf(added);
        foreach (XElement child in old) child.Remove();
    }

    private static void NormalizeNcxPlayOrder(XDocument navigation, string path) {
        var targets = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (XElement node in navigation.Descendants().Where(element => element.Name == Ncx + "navPoint" ||
            element.Name == Ncx + "pageTarget" || element.Name == Ncx + "navTarget")) {
            string source = (string?)node.Element(Ncx + "content")?.Attribute("src") ?? throw new InvalidDataException("NCX target has no source.");
            EpubReference reference = EpubReference.Resolve(path, source);
            string key = reference.Kind == EpubReferenceKind.Container ? reference.ContainerPath + "\0" + reference.Query + "\0" + reference.Fragment : source;
            if (!targets.TryGetValue(key, out int order)) { order = targets.Count + 1; targets.Add(key, order); }
            node.SetAttributeValue("playOrder", order);
        }
    }
}
