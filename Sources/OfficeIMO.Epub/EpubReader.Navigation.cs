namespace OfficeIMO.Epub;

using System.Globalization;

internal static partial class EpubReader {
    private static EpubNavigationResult ReadNavigation(
        Dictionary<string, ZipArchiveEntry> entryIndex,
        EpubPackage? package,
        EpubLoadOptions options,
        EpubDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var result = new EpubNavigationResult();
        if (package == null) return result;

        var limits = new NavigationLimitState();
        if (!string.IsNullOrWhiteSpace(package.NavDocumentPath)) {
            TryReadNavigationDocument(entryIndex, package.NavDocumentPath!, result, options, limits, diagnostics, cancellationToken);
        }

        bool needNcxToc = result.TableOfContents.Count == 0;
        bool needNcxPageList = result.PageList.Count == 0;
        bool needNcxTitleFallback = !needNcxToc;
        if (needNcxTitleFallback) {
            AddNavigationTitles(result.TableOfContents, result.TitleMap, cancellationToken);
        }
        if (!string.IsNullOrWhiteSpace(package.NcxPath) && (needNcxToc || needNcxPageList || needNcxTitleFallback)) {
            TryReadNcxDocument(
                entryIndex,
                package.NcxPath!,
                result,
                includeTableOfContents: needNcxToc,
                includePageList: needNcxPageList,
                includeTitleFallback: needNcxTitleFallback,
                options,
                limits,
                diagnostics,
                cancellationToken);
        }

        if (result.Landmarks.Count == 0) {
            foreach (EpubNavigationItem guideItem in package.Guide) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!TryReserveNavigationItem(1, package.OpfPath, options, limits, diagnostics)) break;
                result.Landmarks.Add(guideItem);
            }
        }

        ValidateNavigationTargets(entryIndex, result, diagnostics, cancellationToken);
        AddNavigationTitles(result.TableOfContents, result.TitleMap, cancellationToken);
        return result;
    }

    private static void TryReadNavigationDocument(
        Dictionary<string, ZipArchiveEntry> entryIndex,
        string navPath,
        EpubNavigationResult result,
        EpubLoadOptions options,
        NavigationLimitState limits,
        EpubDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!entryIndex.TryGetValue(navPath, out ZipArchiveEntry? navEntry)) {
            string code = Uri.TryCreate(navPath, UriKind.Absolute, out _)
                ? "epub.navigation.remote"
                : "epub.navigation.missing";
            diagnostics.Warning(
                code,
                Uri.TryCreate(navPath, UriKind.Absolute, out _)
                    ? $"Remote EPUB navigation document '{navPath}' is not fetched."
                    : $"EPUB navigation document '{navPath}' was not found in archive.",
                navPath);
            return;
        }

        if (navEntry.Length > options.MaxPackageMetadataBytes) {
            diagnostics.Warning(
                "epub.navigation.metadata-size-limit",
                $"EPUB navigation document '{navPath}' exceeds MaxPackageMetadataBytes ({options.MaxPackageMetadataBytes}).",
                navPath);
            return;
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (!TryParseNavigationXhtml(navEntry, options.MaxPackageMetadataBytes, cancellationToken, out XDocument? navDocument)
            || navDocument == null) {
            diagnostics.Warning(
                "epub.navigation.invalid-xml",
                $"EPUB navigation document '{navPath}' could not be parsed.",
                navPath);
            return;
        }
        cancellationToken.ThrowIfCancellationRequested();

        string? baseHref = navDocument
            .Descendants()
            .Where(static element => IsXhtmlName(element, "base"))
            .Select(element => NullIfWhiteSpace(GetUnqualifiedAttribute(element, "href")))
            .FirstOrDefault(static value => value != null);

        foreach (XElement nav in navDocument.Descendants().Where(element => IsXhtmlName(element, "nav"))) {
            cancellationToken.ThrowIfCancellationRequested();
            string type = GetEpubType(nav);
            List<EpubNavigationItem>? destination = ContainsSpaceSeparatedToken(type, "toc")
                ? result.TableOfContents
                : ContainsSpaceSeparatedToken(type, "page-list")
                    ? result.PageList
                    : ContainsSpaceSeparatedToken(type, "landmarks")
                        ? result.Landmarks
                        : null;
            if (destination == null) continue;

            XElement? list = nav.Elements().FirstOrDefault(element => IsXhtmlName(element, "ol"))
                ?? nav.Descendants().FirstOrDefault(element => IsXhtmlName(element, "ol"));
            if (list == null) continue;
            destination.AddRange(ParseHtmlNavigationList(list, navPath, baseHref, 1, options, limits, diagnostics, cancellationToken));
        }
    }

    private static bool TryParseNavigationXhtml(ZipArchiveEntry entry, long maxBytes, CancellationToken token,
        out XDocument? document) {
        byte[] bytes = ReadEntryBytesExact(entry, maxBytes, nameof(EpubLoadOptions.MaxPackageMetadataBytes), token);
        if (TryParseXml(bytes, out document)) return true;
        try {
            string source = DecodeEntryText(bytes);
            string normalized = EpubXhtmlNamedEntities.Normalize(source, token);
            return !string.Equals(normalized, source, StringComparison.Ordinal) && TryParseXml(normalized, out document);
        } catch (DecoderFallbackException) {
            return false;
        }
    }

    private static string NavigationText(XNode node) {
        if (node is XText text) return text.Value;
        if (node is XElement image && IsXhtmlName(image, "img"))
            return GetUnqualifiedAttribute(image, "alt") ?? string.Empty;
        return string.Empty;
    }

    private static IReadOnlyList<EpubNavigationItem> ParseHtmlNavigationList(
        XElement list,
        string navPath,
        string? baseHref,
        int depth,
        EpubLoadOptions options,
        NavigationLimitState limits,
        EpubDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        var items = new List<EpubNavigationItem>();
        foreach (XElement listItem in list.Elements().Where(element => IsXhtmlName(element, "li"))) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!TryReserveNavigationItem(depth, navPath, options, limits, diagnostics)) break;

            XElement? anchor = listItem.Elements().FirstOrDefault(element => IsXhtmlName(element, "a"));
            XElement? labelElement = anchor ?? listItem.Elements().FirstOrDefault(element => IsXhtmlName(element, "span"));
            string label = labelElement == null
                ? NormalizeWhitespace(string.Concat(listItem.Nodes().OfType<XText>().Select(static text => text.Value)))
                : NormalizeWhitespace(string.Concat(labelElement.DescendantNodes().Select(NavigationText)));
            string? href = anchor == null ? null : NullIfWhiteSpace(GetUnqualifiedAttribute(anchor, "href"));
            string? target = null;
            string? fragment = null;
            bool isRemote = false;
            if (href != null && !TryResolveNavigationTarget(navPath, baseHref, href, out target, out fragment, out isRemote)) {
                diagnostics.Warning(
                    "epub.navigation.target-invalid",
                    $"Navigation item '{label}' has invalid href '{href}'.",
                    navPath);
            }

            XElement? childList = listItem.Elements().FirstOrDefault(element => IsXhtmlName(element, "ol"));
            IReadOnlyList<EpubNavigationItem> children = childList == null
                ? Array.Empty<EpubNavigationItem>()
                : ParseHtmlNavigationList(childList, navPath, baseHref, depth + 1, options, limits, diagnostics, cancellationToken);
            if (label.Length == 0) label = target ?? string.Empty;
            items.Add(new EpubNavigationItem {
                Source = EpubNavigationSource.Epub3Navigation,
                Label = label,
                Href = href,
                Target = target,
                Fragment = fragment,
                SemanticType = NullIfWhiteSpace(GetEpubType(anchor ?? listItem)),
                IsRemote = isRemote,
                Children = children
            });
        }
        return items;
    }

    private static void TryReadNcxDocument(
        Dictionary<string, ZipArchiveEntry> entryIndex,
        string ncxPath,
        EpubNavigationResult result,
        bool includeTableOfContents,
        bool includePageList,
        bool includeTitleFallback,
        EpubLoadOptions options,
        NavigationLimitState limits,
        EpubDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!entryIndex.TryGetValue(ncxPath, out ZipArchiveEntry? ncxEntry)) {
            string code = Uri.TryCreate(ncxPath, UriKind.Absolute, out _) ? "epub.ncx.remote" : "epub.ncx.missing";
            diagnostics.Warning(
                code,
                Uri.TryCreate(ncxPath, UriKind.Absolute, out _)
                    ? $"Remote EPUB NCX document '{ncxPath}' is not fetched."
                    : $"EPUB NCX document '{ncxPath}' was not found in archive.",
                ncxPath);
            return;
        }

        if (ncxEntry.Length > options.MaxPackageMetadataBytes) {
            diagnostics.Warning(
                "epub.ncx.metadata-size-limit",
                $"EPUB NCX document '{ncxPath}' exceeds MaxPackageMetadataBytes ({options.MaxPackageMetadataBytes}).",
                ncxPath);
            return;
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (!TryParseEntryXml(ncxEntry, options.MaxPackageMetadataBytes, cancellationToken, out XDocument? ncxDocument)
            || ncxDocument == null) {
            diagnostics.Warning(
                "epub.ncx.invalid-xml",
                $"EPUB NCX document '{ncxPath}' could not be parsed.",
                ncxPath);
            return;
        }
        cancellationToken.ThrowIfCancellationRequested();

        if (includeTableOfContents || includeTitleFallback) {
            XElement? navMap = ncxDocument.Descendants().FirstOrDefault(element => IsNcxName(element, "navMap"));
            if (navMap != null) {
                NavigationLimitState ncxLimits = includeTableOfContents ? limits : new NavigationLimitState();
                IReadOnlyList<EpubNavigationItem> ncxItems = ParseNcxItems(
                    navMap.Elements().Where(element => IsNcxName(element, "navPoint")),
                    ncxPath,
                    1,
                    options,
                    ncxLimits,
                    diagnostics,
                    cancellationToken);
                if (includeTableOfContents) {
                    result.TableOfContents.AddRange(ncxItems);
                } else {
                    AddNavigationTitles(ncxItems, result.TitleMap, cancellationToken);
                }
            }
        }

        if (includePageList) {
            XElement? pageList = ncxDocument.Descendants().FirstOrDefault(element => IsNcxName(element, "pageList"));
            if (pageList != null) {
                result.PageList.AddRange(ParseNcxItems(
                    pageList.Elements().Where(element => IsNcxName(element, "pageTarget")),
                    ncxPath,
                    1,
                    options,
                    limits,
                    diagnostics,
                    cancellationToken));
            }
        }
    }

    private static IReadOnlyList<EpubNavigationItem> ParseNcxItems(
        IEnumerable<XElement> source,
        string ncxPath,
        int depth,
        EpubLoadOptions options,
        NavigationLimitState limits,
        EpubDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        var items = new List<EpubNavigationItem>();
        foreach (XElement element in source) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!TryReserveNavigationItem(depth, ncxPath, options, limits, diagnostics)) break;

            XElement? textElement = element.Elements()
                .FirstOrDefault(child => IsNcxName(child, "navLabel"))?
                .Descendants()
                .FirstOrDefault(child => IsNcxName(child, "text"));
            string label = textElement == null ? string.Empty : NormalizeWhitespace(textElement.Value);
            XElement? content = element.Elements().FirstOrDefault(child => IsNcxName(child, "content"));
            string? href = content == null ? null : NullIfWhiteSpace(GetUnqualifiedAttribute(content, "src"));
            string? target = null;
            string? fragment = null;
            bool isRemote = false;
            if (href != null && !TryResolveNavigationTarget(ncxPath, null, href, out target, out fragment, out isRemote)) {
                diagnostics.Warning(
                    "epub.ncx.target-invalid",
                    $"NCX item '{label}' has invalid src '{href}'.",
                    ncxPath);
            }

            int? playOrder = null;
            if (int.TryParse(GetUnqualifiedAttribute(element, "playOrder"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedOrder)) {
                playOrder = parsedOrder;
            }
            IReadOnlyList<EpubNavigationItem> children = ParseNcxItems(
                element.Elements().Where(child => IsNcxName(child, "navPoint")),
                ncxPath,
                depth + 1,
                options,
                limits,
                diagnostics,
                cancellationToken);
            if (label.Length == 0) label = NullIfWhiteSpace(GetUnqualifiedAttribute(element, "value")) ?? target ?? string.Empty;
            items.Add(new EpubNavigationItem {
                Source = EpubNavigationSource.Ncx,
                Label = label,
                Href = href,
                Target = target,
                Fragment = fragment,
                SemanticType = NullIfWhiteSpace(GetUnqualifiedAttribute(element, "type")),
                PlayOrder = playOrder,
                IsRemote = isRemote,
                Children = children
            });
        }
        return items;
    }

    private static bool TryResolveNavigationTarget(
        string basePath,
        string? baseHref,
        string href,
        out string? target,
        out string? fragment,
        out bool isRemote) {
        target = null;
        fragment = null;
        isRemote = false;
        if (string.IsNullOrWhiteSpace(href)) return false;

        EpubReference resolved = EpubReference.Resolve(basePath, baseHref, href);
        if (!resolved.IsValid || resolved.Kind == EpubReferenceKind.Data) return false;
        target = resolved.Kind == EpubReferenceKind.Container
            ? resolved.ContainerPath
            : resolved.Target;
        fragment = resolved.Fragment;
        isRemote = resolved.Kind == EpubReferenceKind.External;
        return !string.IsNullOrWhiteSpace(target);
    }

    private static bool TryReserveNavigationItem(
        int depth,
        string sourcePath,
        EpubLoadOptions options,
        NavigationLimitState limits,
        EpubDiagnosticCollector diagnostics) {
        if (depth > options.MaxNavigationDepth) {
            if (!limits.DepthLimitReported) {
                limits.DepthLimitReported = true;
                diagnostics.Warning(
                    "epub.navigation.depth-limit",
                    $"EPUB navigation nesting was truncated at MaxNavigationDepth ({options.MaxNavigationDepth}).",
                    sourcePath);
            }
            return false;
        }
        if (limits.Count >= options.MaxNavigationItems) {
            if (!limits.CountLimitReported) {
                limits.CountLimitReported = true;
                diagnostics.Warning(
                    "epub.navigation.item-count-limit",
                    $"EPUB navigation was truncated at MaxNavigationItems ({options.MaxNavigationItems}).",
                    sourcePath);
            }
            return false;
        }
        limits.Count++;
        return true;
    }

    private static void AddNavigationTitles(
        IEnumerable<EpubNavigationItem> items,
        Dictionary<string, string> titleMap,
        CancellationToken cancellationToken) {
        foreach (EpubNavigationItem item in items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!item.IsRemote && !string.IsNullOrWhiteSpace(item.Target) && !string.IsNullOrWhiteSpace(item.Label) &&
                !titleMap.ContainsKey(item.Target!)) {
                titleMap[item.Target!] = item.Label;
            }
            AddNavigationTitles(item.Children, titleMap, cancellationToken);
        }
    }

    private static void ValidateNavigationTargets(
        IReadOnlyDictionary<string, ZipArchiveEntry> entryIndex,
        EpubNavigationResult navigation,
        EpubDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        var reported = new HashSet<string>(StringComparer.Ordinal);
        ValidateNavigationTargets(entryIndex, navigation.TableOfContents, reported, diagnostics, cancellationToken);
        ValidateNavigationTargets(entryIndex, navigation.PageList, reported, diagnostics, cancellationToken);
        ValidateNavigationTargets(entryIndex, navigation.Landmarks, reported, diagnostics, cancellationToken);
    }

    private static void ValidateNavigationTargets(
        IReadOnlyDictionary<string, ZipArchiveEntry> entryIndex,
        IEnumerable<EpubNavigationItem> items,
        HashSet<string> reported,
        EpubDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        foreach (EpubNavigationItem item in items) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!string.IsNullOrWhiteSpace(item.Target)) {
                string target = item.Target!;
                if (item.IsRemote && reported.Add("remote\n" + target)) {
                    diagnostics.Info(
                        "epub.navigation.remote-target",
                        $"EPUB navigation references remote target '{target}'. Remote content is not fetched.",
                        target);
                } else if (!item.IsRemote && !entryIndex.ContainsKey(target) && reported.Add("missing\n" + target)) {
                    diagnostics.Warning(
                        "epub.navigation.target-missing",
                        $"EPUB navigation references missing archive resource '{target}'.",
                        target);
                }
            }
            ValidateNavigationTargets(entryIndex, item.Children, reported, diagnostics, cancellationToken);
        }
    }
}
