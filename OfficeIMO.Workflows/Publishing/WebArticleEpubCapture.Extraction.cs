using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Html;
using System.Globalization;

namespace OfficeIMO.Workflows;

public static partial class WebArticleEpubCapture {
    private const string Boilerplate =
        "script,style,template,noscript,nav,aside,form,dialog,body > header,footer:not(article footer),link," +
        "[hidden],[aria-hidden=true],[role=navigation],[role=complementary],[role=banner],[role=contentinfo]," +
        "#sidebar,.sidebar,#comments,.comments,.comment-list,#disqus_thread,.related-posts,.share-buttons,.cookie-banner,.advertisement";

    private static readonly HashSet<string> ArticleElements = new(StringComparer.Ordinal) {
        "a", "abbr", "article", "b", "bdi", "bdo", "blockquote", "br", "caption", "cite", "code", "col", "colgroup",
        "dd", "del", "dfn", "div", "dl", "dt", "em", "figcaption", "figure", "footer", "h1", "h2", "h3",
        "h4", "h5", "h6", "header", "hr", "i", "img", "ins", "kbd", "li", "mark", "ol", "p", "pre", "q",
        "rp", "rt", "ruby", "s", "samp", "section", "small", "span", "strong", "sub", "sup", "table", "tbody",
        "td", "tfoot", "th", "thead", "time", "tr", "u", "ul", "var", "wbr"
    };

    private static readonly HtmlUrlPolicy ArticleLinkPolicy = HtmlUrlPolicy.CreateWebOnlyProfile();

    private sealed record ArticleSelection(IElement Content, WebArticleMetadata Metadata, string? Direction,
        IReadOnlyDictionary<IElement, string?> ImageNames, IReadOnlyDictionary<IElement, string> TaskNames);
    private readonly record struct ArticleText(int Characters, int Linked, int Elements, int Paragraphs);

    private static ArticleSelection SelectArticle(IHtmlDocument document, Uri baseUrl, Uri responseUrl,
        bool includeQuery, CancellationToken token) {
        StructuredArticle structured = ReadStructuredMetadata(document, baseUrl, token);
        string? title = Meta(document, "property", "og:title");
        string? author = Meta(document, "name", "author");
        string? published = Meta(document, "property", "article:published_time");
        string? language = document.DocumentElement?.GetAttribute("lang") ??
            document.DocumentElement?.GetAttribute("xml:lang");
        string? canonical = document.QuerySelector("link[rel~=canonical]")?.GetAttribute("href");
        string? site = Meta(document, "property", "og:site_name");
        string? ogUrl = Meta(document, "property", "og:url");
        string? ogLocale = Meta(document, "property", "og:locale");

        var boilerplate = new HashSet<IElement>(document.QuerySelectorAll(Boilerplate));
        IElement body = document.Body!;
        IElement selected = body;
        double best = double.NegativeInfinity;
        ArticleText text = Score(body);
        if (text.Characters == 0 || text.Characters == text.Linked)
            throw new InvalidDataException("The web page contains no readable static article text.");

        // Accessible names may refer to a label outside the article or hidden in the source.
        IReadOnlyDictionary<IElement, string?> imageNames = CaptureImageNames(selected, token);
        IReadOnlyDictionary<IElement, string> taskNames = CaptureTaskNames(selected, token);
        foreach (IElement element in boilerplate) element.Remove();
        IElement scope = selected.Closest("article") ?? selected.Closest("main") ?? selected;
        title = FirstValue(title, structured.Title, ElementValue(scope, "[itemprop~=headline]"),
            ElementValue(scope, "h1"), document.Title, responseUrl.IdnHost)!;
        author = FirstValue(author, structured.Author, ElementValue(scope, "[itemprop~=author],a[rel~=author],.byline"));
        published = FirstValue(published, structured.Date,
            ElementValue(scope, "[itemprop~=datePublished],time[datetime]"));
        language = new[] { FindLanguage(selected), language,
            structured.Language, ElementValue(scope, "[itemprop~=inLanguage]"), ogLocale?.Replace('_', '-') }
            .Select(value => value?.Trim()).FirstOrDefault(value => value?.Length <= 100 && Epub.EpubLanguageTag.IsWellFormed(value));
        Uri canonicalUrl = ResolveWebUri(baseUrl, canonical) ?? structured.Url ??
            ResolveWebUri(baseUrl, ogUrl) ?? responseUrl;
        site = FirstValue(site, structured.SiteName, ElementValue(scope, "[itemprop~=publisher] [itemprop~=name]"),
            ElementValue(scope, "[itemprop~=publisher]"));
        return new ArticleSelection(selected, new WebArticleMetadata(title, author, published, language,
            AttributionUri(canonicalUrl, includeQuery), site), FindDirection(selected), imageNames, taskNames);

        ArticleText Score(IElement element) {
            token.ThrowIfCancellationRequested();
            if (boilerplate.Contains(element)) return default;
            int characters = 0, linked = 0, elements = 1, paragraphs = 0;
            foreach (INode child in element.ChildNodes) {
                if (child is IElement nested) {
                    ArticleText part = Score(nested);
                    characters += part.Characters;
                    linked += part.Linked;
                    elements += part.Elements;
                    paragraphs += part.Paragraphs;
                } else if (child is IText plain) {
                    foreach (char character in plain.Data)
                        if (!char.IsWhiteSpace(character)) characters++;
                }
            }
            if (element.LocalName == "a") linked = characters;
            if (element.LocalName == "p" && characters - linked >= 20) paragraphs++;
            double semantic = element.LocalName switch {
                "article" => 1.65,
                "main" => 1.25,
                "section" or "div" => 1.0,
                "body" => 0.7,
                _ => 0
            };
            if ((semantic > 0 || KeepSelectedContainer(element)) &&
                element.GetAttribute("itemprop")?.Split(' ').Contains("articleBody", StringComparer.Ordinal) == true)
                semantic = 1.85;
            if (semantic > 0 && characters > linked && (element == body || characters - linked >= 20)) {
                double prose = characters - linked;
                double score = semantic * Math.Sqrt(prose) * (1 + Math.Min(paragraphs, 12) * 0.06)
                    * (prose / characters) * (0.6 + 0.4 * Math.Min(1, prose / elements / 25));
                if (score > best) { best = score; selected = element; }
            }
            return new ArticleText(characters, linked, elements, paragraphs);
        }
    }

    private static bool KeepSelectedContainer(IElement element) =>
        element.LocalName is "blockquote" or "dl" or "figure" or "ol" or "p" or "pre" or "table" or "ul";

    private static string? FindLanguage(IElement element) {
        for (IElement? parent = element; parent != null; parent = parent.ParentElement) {
            string? language = FirstValue(parent.GetAttribute("lang"), parent.GetAttribute("xml:lang"));
            if (Epub.EpubLanguageTag.IsWellFormed(language)) return language;
        }
        return null;
    }

    private static string? FindDirection(IElement element) {
        for (IElement? parent = element; parent != null; parent = parent.ParentElement) {
            if (NormalizeDirection(parent.GetAttribute("dir")) is string direction) return direction;
        }
        return null;
    }

    private static string? NormalizeDirection(string? value) {
        string? direction = value?.Trim().ToLowerInvariant();
        return direction is "ltr" or "rtl" or "auto" ? direction : null;
    }

    private static bool IsStaticTaskCheckbox(IElement element) =>
        element is IHtmlInputElement &&
        string.Equals(element.GetAttribute("type"), "checkbox", StringComparison.OrdinalIgnoreCase) &&
        HtmlFormControlSemantics.IsEffectivelyDisabled(element);

    private static IReadOnlyDictionary<IElement, string> CaptureTaskNames(IElement content, CancellationToken token) {
        var names = new Dictionary<IElement, string>();
        var context = new HtmlAccessibilitySemantics.HtmlAccessibleNameContext();
        foreach (IElement input in content.QuerySelectorAll("input[aria-label],input[aria-labelledby]")) {
            token.ThrowIfCancellationRequested();
            if (!IsStaticTaskCheckbox(input)) continue;
            string name = HtmlAccessibilitySemantics.GetAccessibleName(input, includeTextFallback: false, context);
            if (name.Length != 0) names.Add(input, name);
        }
        return names;
    }

    private static int AppendTaskNameFallbacks(ArticleSelection article, int remainingReferences, CancellationToken token) {
        var context = new HtmlAccessibilitySemantics.HtmlAccessibleNameContext();
        var namedItems = new Dictionary<IElement, bool>();
        foreach (var task in article.TaskNames) {
            token.ThrowIfCancellationRequested();
            IElement input = task.Key;
            string name = task.Value;
            if (input.ParentElement is not IElement parent || !article.Content.Contains(input)) continue;
            if (input.Closest("li") is IElement item) {
                if (!namedItems.TryGetValue(item, out bool hasVisibleLabel)) {
                    hasVisibleLabel = context.GetBoundedText(item).Length != 0;
                    namedItems.Add(item, hasVisibleLabel);
                }
                if (hasVisibleLabel) continue;
            }
            remainingReferences -= name.Length;
            if (remainingReferences < 0)
                throw new InvalidDataException("Expanded task names exceed the collection character limit.");
            parent.InsertBefore(input.Owner!.CreateTextNode(name), input.NextSibling);
        }
        return remainingReferences;
    }

    private static async Task<int> PrepareContentAsync(ArticleSelection article, Uri baseUrl, Uri responseUrl, string chapterId,
        int remainingReferences, ArticleImages images, CancellationToken token) {
        IElement content = article.Content;
        foreach (IElement equation in content.QuerySelectorAll("math")) {
            token.ThrowIfCancellationRequested();
            if (equation.NamespaceUri != "http://www.w3.org/1998/Math/MathML" || equation.ParentElement?.Closest("math") != null)
                continue;
            images.Skip(responseUrl, "A MathML equation was omitted from the static article.");
            string? description = FirstValue(equation.GetAttribute("aria-label"), equation.GetAttribute("alttext"));
            if (description == null) equation.Remove();
            else equation.Replace(equation.Owner!.CreateTextNode(description));
        }
        foreach (IElement element in content.QuerySelectorAll("iframe,object,embed,canvas,svg,video,audio,track,input,textarea,button,select,meta")) {
            token.ThrowIfCancellationRequested();
            if (IsStaticTaskCheckbox(element)) {
                // The EPUB importer renders this read-only control as a text marker.
                foreach (IAttr attribute in element.Attributes.ToArray()) {
                    if (attribute.Name is not ("type" or "disabled" or "checked"))
                        element.RemoveAttribute(attribute.Name);
                }
                element.SetAttribute("disabled", "disabled");
                continue;
            }
            if (element.LocalName is "iframe" or "object" or "embed" or "canvas" or "svg" or "video" or "audio" &&
                element.ParentElement != null)
                images.Skip(baseUrl, "An embedded media element was omitted from the static article.");
            element.Remove();
        }
        var pictures = new Dictionary<IElement, IElement[]>();
        foreach (IElement picture in content.QuerySelectorAll("picture")) {
            IElement? image = picture.QuerySelector("img");
            if (image != null) {
                pictures.Add(image, picture.Children.Where(element => element.LocalName == "source").Take(16).ToArray());
                picture.Replace(image);
            } else {
                images.Skip(baseUrl, "A picture element had no image fallback.");
                picture.Remove();
            }
        }
        var anchors = new Dictionary<string, string>(StringComparer.Ordinal);
        var destinationIds = new Dictionary<IElement, string>();
        var tableHeaders = new Dictionary<string, (IElement Header, IElement Table, string Id)>(StringComparer.Ordinal);
        bool keepContainer = KeepSelectedContainer(content);
        if (content.GetAttribute("id") is string containerId && containerId.Length > 0) {
            string destination = keepContainer ? chapterId + "-content" : chapterId;
            anchors.Add(containerId, destination);
            if (keepContainer) destinationIds.Add(content, destination);
        }
        foreach (IElement element in content.QuerySelectorAll("[id]")) {
            token.ThrowIfCancellationRequested();
            if (!ArticleElements.Contains(element.LocalName)) continue;
            if (element.Id is string original && RegisterAnchor(element, original) is string id && element.LocalName == "th" &&
                element.Closest("table") is IElement table)
                tableHeaders.Add(original, (element, table, id));
        }
        // A real ID takes precedence over a legacy name regardless of document order.
        foreach (IElement anchor in content.QuerySelectorAll("a[name]")) {
            token.ThrowIfCancellationRequested();
            RegisterAnchor(anchor, anchor.GetAttribute("name"));
        }
        IEnumerable<IElement> elements = content.QuerySelectorAll("*");
        if (keepContainer) elements = new[] { content }.Concat(elements);
        foreach (IElement element in elements) {
            token.ThrowIfCancellationRequested();
            if (element is IHtmlInputElement) continue;
            if (!ArticleElements.Contains(element.LocalName)) {
                element.Replace(element.ChildNodes.ToArray());
                continue;
            }
            string? uri = null;
            string? alt = null;
            if (element.LocalName == "img") {
                article.ImageNames.TryGetValue(element, out alt);
                int addedCharacters = (alt?.Length ?? 0) - (element.GetAttribute("alt")?.Length ?? 0);
                if (addedCharacters > 0) {
                    remainingReferences -= addedCharacters;
                    if (remainingReferences < 0)
                        throw new InvalidDataException("Expanded image names exceed the collection character limit.");
                }
                pictures.TryGetValue(element, out IElement[]? choices);
                if (alt == null) {
                    Uri location = ImageCandidates(element, choices).Select(candidate => ResolveWebUri(baseUrl, candidate.Url))
                        .FirstOrDefault(candidate => candidate != null) ?? responseUrl;
                    images.Skip(location, "An image without a source description or decorative designation was omitted.");
                } else {
                    uri = await CaptureImageAsync(element, choices, baseUrl, responseUrl, images, token).ConfigureAwait(false);
                }
                if (uri == null) {
                    if (destinationIds.TryGetValue(element, out string? imageId)) {
                        IElement replacement = element.Owner!.CreateElement("span");
                        replacement.Id = imageId;
                        replacement.TextContent = alt ?? string.Empty;
                        element.Replace(replacement);
                    } else if (string.IsNullOrWhiteSpace(alt)) element.Remove();
                    else element.Replace(element.Owner!.CreateTextNode(alt!));
                    continue;
                }
            } else if (element.LocalName == "a") {
                uri = ResolveArticleLink(element.GetAttribute("href"), baseUrl, responseUrl, article.Metadata.CanonicalUrl, anchors);
            }
            // Keep the semantic HTML and the limited attributes with reflowable meaning.
            bool isCell = element.LocalName is "td" or "th";
            foreach (IAttr attribute in element.Attributes.ToArray()) {
                string name = attribute.Name;
                if (name is "lang" or "xml:lang" && Epub.EpubLanguageTag.IsWellFormed(attribute.Value)) continue;
                if (name == "dir" && NormalizeDirection(attribute.Value) is string direction) {
                    element.SetAttribute(name, direction);
                    continue;
                }
                if (element.LocalName == "ol" && name == "reversed") {
                    element.SetAttribute(name, "reversed");
                    continue;
                }
                if ((element.LocalName == "ol" && name == "start" ||
                    element.LocalName == "li" && element.ParentElement?.LocalName == "ol" && name == "value") &&
                    HtmlIntegerSemantics.TryParseInteger(attribute.Value, out int number)) {
                    element.SetAttribute(name, number.ToString(CultureInfo.InvariantCulture));
                    continue;
                }
                if ((isCell && (name is "rowspan" or "colspan") || (element.LocalName is "col" or "colgroup") && name == "span") &&
                    HtmlIntegerSemantics.TryParseNonNegativeInteger(attribute.Value, out int span) &&
                    (span > 0 || name == "rowspan")) {
                    element.SetAttribute(name, span.ToString(CultureInfo.InvariantCulture));
                    continue;
                }
                if (element.LocalName == "th" && name == "scope") {
                    string scope = attribute.Value.Trim().ToLowerInvariant();
                    if (scope is "row" or "col" or "rowgroup" or "colgroup") {
                        element.SetAttribute(name, scope);
                        continue;
                    }
                }
                if (isCell && name == "headers") {
                    string headers = ResolveTableHeaders(element, attribute.Value, tableHeaders);
                    if (headers.Length > 0) {
                        remainingReferences -= headers.Length;
                        if (remainingReferences < 0)
                            throw new InvalidDataException("Resolved article references exceed the collection character limit.");
                        element.SetAttribute(name, headers);
                        continue;
                    }
                }
                element.RemoveAttribute(name);
            }
            if (uri != null) {
                remainingReferences -= uri.Length;
                if (remainingReferences < 0)
                    throw new InvalidDataException("Resolved article references exceed the collection character limit.");
                element.SetAttribute(element.LocalName == "img" ? "src" : "href", uri);
            }
            if (destinationIds.TryGetValue(element, out string? id)) element.SetAttribute("id", id);
            if (element.LocalName == "img") element.SetAttribute("alt", alt ?? string.Empty);
        }
        return AppendTaskNameFallbacks(article, remainingReferences, token);

        string? RegisterAnchor(IElement element, string? original) {
            if (original == null || original.Length == 0 || original.Length > MaximumUrlCharacters ||
                anchors.ContainsKey(original)) return null;
            if (!destinationIds.TryGetValue(element, out string? id)) {
                id = chapterId + "-anchor-" + anchors.Count.ToString(CultureInfo.InvariantCulture);
                destinationIds.Add(element, id);
            }
            anchors.Add(original, id);
            return id;
        }
    }

    private static string ResolveTableHeaders(IElement cell, string value,
        IReadOnlyDictionary<string, (IElement Header, IElement Table, string Id)> tableHeaders) {
        IElement? table = cell.Closest("table");
        if (table == null) return string.Empty;
        if (value.Length > MaximumUrlCharacters)
            throw new InvalidDataException("A table header relationship exceeds the article reference character limit.");
        var ids = new List<string>();
        foreach (string original in value.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries)) {
            if (tableHeaders.TryGetValue(original, out var header) && ReferenceEquals(header.Table, table) &&
                !ReferenceEquals(header.Header, cell))
                ids.Add(header.Id);
        }
        return string.Join(" ", ids.Distinct(StringComparer.Ordinal));
    }

    private static string? ResolveArticleLink(string? href, Uri baseUrl, Uri responseUrl, Uri canonicalUrl,
        IReadOnlyDictionary<string, string> anchors) {
        if (href == null || href.Length > MaximumUrlCharacters) return null;
        string allowed = HtmlUrlPolicyEvaluator.ResolveUrl(href, baseUrl, ArticleLinkPolicy);
        if (Uri.TryCreate(allowed, UriKind.Absolute, out Uri? contact) && contact.Scheme is "mailto" or "tel")
            return allowed;
        Uri? absolute = ResolveWebUri(baseUrl, allowed);
        if (absolute == null) return null;
        if (absolute.Fragment.Length != 0 && (allowed.StartsWith("#", StringComparison.Ordinal) ||
            Uri.Compare(absolute, responseUrl, UriComponents.HttpRequestUrl, UriFormat.UriEscaped, StringComparison.Ordinal) == 0)) {
            string fragment = Uri.UnescapeDataString(absolute.Fragment.Substring(1));
            if (anchors.TryGetValue(fragment, out string? destination)) return "#" + destination;
            return new UriBuilder(canonicalUrl) { Fragment = absolute.Fragment }.Uri.AbsoluteUri;
        }
        return absolute.AbsoluteUri;
    }

    private static async Task<string?> CaptureImageAsync(IElement image, IElement[]? sources, Uri baseUrl, Uri responseUrl,
        ArticleImages images, CancellationToken token) {
        var attempted = new HashSet<Uri>();
        var skipped = new List<(Uri Url, string Reason)>();
        bool tiny = LooksTiny(image);
        foreach (var (candidate, lazy) in ImageCandidates(image, sources)) {
            token.ThrowIfCancellationRequested();
            if (ResolveWebUri(baseUrl, candidate) is not Uri uri) continue;
            uri = new UriBuilder(uri) { Fragment = string.Empty }.Uri;
            if (!attempted.Add(uri)) continue;
            string? failure = (!lazy && tiny) || LooksLikeTrackingPixel(uri)
                ? "A tracking pixel or tiny image was omitted."
                : await images.CollectAsync(uri, responseUrl, token).ConfigureAwait(false);
            if (failure == null) {
                foreach (var (url, reason) in skipped) images.Skip(url, reason, omission: false);
                return uri.AbsoluteUri;
            }
            skipped.Add((uri, failure));
        }
        if (attempted.Count == 0) images.Skip(baseUrl, "An image without a usable HTTP(S) source was omitted.");
        foreach (var (url, reason) in skipped) images.Skip(url, reason);
        return null;
    }

    private static IEnumerable<(string? Url, bool Lazy)> ImageCandidates(IElement image, IElement[]? sources) {
        foreach (string name in new[] { "data-src", "data-original", "data-lazy-src" })
            if (image.GetAttribute(name) is string url) yield return (url, true);
        IEnumerable<IElement> responsive = (sources ?? Array.Empty<IElement>()).Concat(new[] { image });
        foreach (IElement item in responsive) {
            foreach (string name in new[] { "data-srcset", "srcset" }) {
                string? set = item.GetAttribute(name);
                if (string.IsNullOrWhiteSpace(set)) continue;
                foreach (var candidate in HtmlSrcSetParser.Parse(set!, HtmlConversionLimits.DefaultMaxResponsiveImageCandidates))
                    yield return (candidate.Url, name == "data-srcset");
            }
        }
        yield return (image.GetAttribute("src"), false);
    }

    private static bool LooksTiny(IElement image) =>
        TinyDimension(image.GetAttribute("width")) || TinyDimension(image.GetAttribute("height"));

    private static bool LooksLikeTrackingPixel(Uri? image) {
        if (image == null) return false;
        string path = image.AbsolutePath;
        string leaf = path.Substring(path.LastIndexOf('/') + 1);
        int extension = leaf.LastIndexOf('.');
        if (extension >= 0) leaf = leaf.Substring(0, extension);
        return leaf.ToLowerInvariant() is "pixel" or "tracking-pixel" or "beacon";
    }

    private static bool TinyDimension(string? value) =>
        int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int dimension) && dimension <= 2;

    private static string? Meta(IHtmlDocument document, string attribute, string key) =>
        document.QuerySelector($"meta[{attribute}='{key}']")?.GetAttribute("content");

    private static string? ElementValue(IElement root, string selector) {
        IElement? element = root.QuerySelector(selector);
        return element == null ? null : FirstValue(element.GetAttribute("content"),
            element.GetAttribute("datetime"), element.TextContent);
    }

    private static string? FirstValue(params string?[] values) {
        string? value = values.FirstOrDefault(candidate => !string.IsNullOrWhiteSpace(candidate));
        if (value == null) return null;
        // Bound source metadata independently of the article body.
        value = value.Trim();
        const int limit = 1024;
        if (value.Length <= limit) return value;
        return value.Substring(0, char.IsHighSurrogate(value[limit - 1]) ? limit - 1 : limit);
    }
}
