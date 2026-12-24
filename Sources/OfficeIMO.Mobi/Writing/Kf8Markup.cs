using System.Xml;
using System.Xml.Linq;
using AngleSharp;
using AngleSharp.Dom;
using AngleSharp.Xhtml;
using AngleSharp.Html.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Epub;
using OfficeIMO.Html;
using static OfficeIMO.Mobi.Kf8Binary;

namespace OfficeIMO.Mobi;

internal sealed class Kf8Markup(Kf8Resources resources, Kf8Styles styles, Action<string, string, string?> omit, CancellationToken token) {
    private const string XhtmlNamespace = "http://www.w3.org/1999/xhtml";
    private static readonly IMarkupFormatter Formatter = XhtmlMarkupFormatter.Instance;
    private static readonly HashSet<string> RetainedAttributes = new(StringComparer.OrdinalIgnoreCase) {
        "id", "class", "style", "title", "lang", "xml:lang", "dir", "alt", "width", "height", "colspan", "rowspan",
        "scope", "headers", "start", "reversed", "value", "type", "role", "aria-label", "aria-labelledby", "aria-describedby"
    };
    private readonly Dictionary<string, string?> _stylesheets = new(StringComparer.Ordinal);
    private int _elements;
    private int _tokens;

    internal Part Read(EpubChapter chapter, int number) {
        token.ThrowIfCancellationRequested();
        IHtmlDocument document = ParseChapter(chapter);
        IElement html = document.DocumentElement ?? throw new InvalidDataException("A chapter has no HTML root.");
        IElement body = document.Body ?? throw new InvalidDataException("A chapter has no HTML body.");
        IElement head = document.Head ?? document.CreateElement("head");
        var part = new Part(chapter.Path, number, html, head, body);
        RewriteHead(part, chapter.BaseHref);
        RewriteAttributes(html, part, chapter.BaseHref);
        RewriteAttributes(part.Head, part, chapter.BaseHref);
        RewriteAttributes(body, part, chapter.BaseHref);
        html.SetAttribute("xmlns", XhtmlNamespace);
        body.SetAttribute("aid", Base32(number, 4));
        RewriteBody(part, chapter.BaseHref);
        if (chapter.IsLinear == false)
            omit("AZW3_NONLINEAR_APPROXIMATED", "A non-linear spine entry is included in the AZW3 reading order.", chapter.Path);
        return part;
    }

    private IHtmlDocument ParseChapter(EpubChapter chapter) {
        if (string.Equals(chapter.MediaType, "application/xhtml+xml", StringComparison.OrdinalIgnoreCase)) {
            var limits = new HtmlConversionLimits {
                MaxInputCharacters = MobiHeader.MaximumExpandedText,
                MaxHtmlNodes = Math.Max(1, 150_000 - _elements), MaxHtmlDepth = 68
            };
            XDocument tree = ParseXhtml(chapter.Html!, limits);
            if (tree.Root?.Name != XName.Get("html", XhtmlNamespace))
                throw new InvalidDataException("An EPUB XHTML chapter must have a namespaced html root.");
            _elements += tree.DescendantNodes().Count();
            if (_elements > 150_000) throw new InvalidDataException("AZW3 chapter markup exceeds its aggregate node limit.");
            // Normalize XHTML names to the default namespace before the DOM retains their prefixes.
            tree.Root.DescendantsAndSelf().Attributes().Where(attribute =>
                attribute.IsNamespaceDeclaration && attribute.Value == XhtmlNamespace).Remove();
            tree.Root.SetAttributeValue("xmlns", XhtmlNamespace);
            return HtmlXmlDocumentParser.CreateDocument(tree, limits, token, skipProcessingInstructions: true);
        }
        var parserOptions = new HtmlParserOptions {
            SkipComments = true,
            OnCreated = (_, _) => {
                if (++_elements > 150_000) throw new InvalidDataException("AZW3 chapter markup exceeds its aggregate element limit.");
            },
            OnToken = (_, _) => {
                token.ThrowIfCancellationRequested();
                if (++_tokens > 300_000) throw new InvalidDataException("AZW3 chapter markup exceeds its aggregate token limit.");
            }
        };
        HtmlParseDepthGuard.Configure(ref parserOptions, MobiReader.MaximumParsedDepth, static _ => NestingLimit());
        var parser = new HtmlParser(parserOptions);
        return parser.ParseDocument(chapter.Html!);
    }

    private static InvalidDataException NestingLimit() => new("AZW3 chapter markup exceeds the supported body nesting limit.");

    private XDocument ParseXhtml(string source, HtmlConversionLimits limits) {
        try {
            return Load(source);
        } catch (XmlException original) {
            string normalized = EpubXhtmlNamedEntities.Normalize(source, token);
            if (string.Equals(normalized, source, StringComparison.Ordinal))
                throw new InvalidDataException("An EPUB XHTML chapter is not well-formed XML.", original);
            try {
                return Load(normalized);
            } catch (XmlException exception) {
                throw new InvalidDataException("An EPUB XHTML chapter is not well-formed XML.", exception);
            }
        }

        XDocument Load(string markup) {
            using var xml = XmlReader.Create(new StringReader(markup), new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Ignore,
                XmlResolver = null,
                MaxCharactersInDocument = MobiHeader.MaximumExpandedText
            });
            return HtmlXmlDocumentParser.Load(xml, limits, token);
        }
    }

    private void RewriteHead(Part part, string? baseHref) {
        foreach (IElement element in part.Head.Children.ToArray()) {
            switch (element.LocalName) {
                case "title":
                    RewriteAttributes(element, part, baseHref);
                    break;
                case "style":
                    string css = styles.Rewrite(element.TextContent, part.Path, baseHref);
                    ReplaceWithFlow(element, css.Length == 0 ? null : resources.AddStyle(css));
                    break;
                case "link" when HasToken(element.GetAttribute("rel"), "stylesheet"):
                    if (HasToken(element.GetAttribute("rel"), "alternate") || element.HasAttribute("disabled")) {
                        omit("AZW3_STYLESHEET_OMITTED", "An alternate or disabled stylesheet was omitted.", part.Path);
                        element.Remove();
                        break;
                    }
                    var reference = EpubReference.Resolve(part.Path, baseHref, element.GetAttribute("href") ?? "");
                    string? flow = null;
                    if (reference.ContainerPath is { } path && reference.Query == null && reference.Fragment == null) {
                        if (!_stylesheets.TryGetValue(path, out flow)) {
                            string? source = resources.FindStylesheet(reference);
                            string rendered = source == null ? "" : styles.Rewrite(source, path);
                            flow = rendered.Length == 0 ? null : resources.AddStyle(rendered);
                            _stylesheets.Add(path, flow);
                        }
                    }
                    if (flow == null)
                        omit("AZW3_STYLESHEET_OMITTED", "An EPUB stylesheet is unavailable or outside the supported KF8 profile.", reference.ContainerPath ?? part.Path);
                    ReplaceWithFlow(element, flow);
                    break;
                case "script":
                    Script(part.Path);
                    element.Remove();
                    break;
                default:
                    element.Remove();
                    break;
            }
        }

        static void ReplaceWithFlow(IElement element, string? flow) {
            if (flow == null) {
                element.Remove();
                return;
            }
            var link = element.Owner!.CreateElement("link");
            link.SetAttribute("rel", "stylesheet");
            link.SetAttribute("type", "text/css");
            link.SetAttribute("href", flow);
            if (element.GetAttribute("media") is { } media) link.SetAttribute("media", media);
            element.Replace(link);
        }
    }

    private void RewriteBody(Part part, string? baseHref) {
        var pending = new Stack<(IElement Element, int Depth)>();
        PushChildren(part.Body, 1);
        while (pending.Count != 0) {
            token.ThrowIfCancellationRequested();
            var (element, depth) = pending.Pop();
            if (depth > MobiReader.MaximumBodyDepth)
                throw NestingLimit();
            string name = element.LocalName;
            bool svgWrapper = name == "svg";
            if (svgWrapper) {
                IElement? raster = TryReplaceSvgImage(element);
                if (raster == null) {
                    omit("AZW3_SVG_OMITTED", "An inline SVG outside the supported raster wrapper profile was omitted.", part.Path);
                    element.Remove();
                    continue;
                }
                element = raster;
                name = "img";
            }
            if (name == "script") {
                Script(part.Path);
                element.Remove();
                continue;
            }
            if (name is "audio" or "video" or "iframe" or "object" or "embed" or "form" or "input" or "select" or
                "button" or "textarea" or "canvas" or "math" or "template" or "noscript" or "style" or "link") {
                omit("AZW3_MARKUP_OMITTED", "The static AZW3 profile omitted an unsupported element.", part.Path + "#" + name);
                element.Remove();
                continue;
            }

            string? href = element.GetAttribute("href");
            string? src = element.GetAttribute("src");
            string? legacyAnchor = name == "a" ? element.GetAttribute("name") : null;
            if (element.HasAttribute("srcset"))
                omit("AZW3_RESPONSIVE_IMAGE_OMITTED", "The AZW3 profile retains the primary raster source only.", part.Path);
            RewriteAttributes(element, part, baseHref);
            if (name == "a" && href != null) AddLink(element, href, part, baseHref);
            if (name == "img") {
                if (src == null || !AddImage(element, src, part, baseHref)) {
                    omit("AZW3_IMAGE_OMITTED", "An EPUB image is missing or is outside the embedded PNG, JPEG and GIF profile.", part.Path);
                    var alt = element.Owner!.CreateElement("span");
                    alt.TextContent = element.GetAttribute("alt") ?? "";
                    if (element.GetAttribute("id") is { } imageId) alt.Id = imageId;
                    if (element.GetAttribute("style") is { } style) alt.SetAttribute("style", style);
                    if (element.GetAttribute("class") is { } className) alt.SetAttribute("class", className);
                    if (element.HasAttribute("hidden")) alt.SetAttribute("hidden", "hidden");
                    element.Replace(alt);
                    element = alt;
                } else if (svgWrapper) {
                    omit("AZW3_SVG_LAYOUT_OMITTED", "An SVG raster wrapper was replaced with an image without its SVG sizing and layout.", part.Path);
                }
            }
            if (string.IsNullOrEmpty(element.Id) && !string.IsNullOrEmpty(legacyAnchor)) element.Id = legacyAnchor;
            if (element.Id is { Length: > 0 } id && !part.Anchors.ContainsKey(id)) {
                string aid = Base32(part.Number, 4) + Base32(part.Anchors.Count + 1, 4);
                element.SetAttribute("aid", aid);
                part.Anchors.Add(id, element);
            }
            PushChildren(element, depth + 1);
        }

        void PushChildren(IElement parent, int depth) {
            for (IElement? child = parent.LastElementChild; child != null; child = child.PreviousElementSibling) {
                // The Kindle HTML parser inserts row and column groups that XHTML can omit.
                int implied = (parent.LocalName, child.LocalName) switch {
                    ("table", "tr" or "col") => 1,
                    ("table", "td" or "th") => 2,
                    ("tbody" or "thead" or "tfoot", "td" or "th") => 1,
                    _ => 0
                };
                pending.Push((child, depth + implied));
            }
        }
    }

    private static IElement? TryReplaceSvgImage(IElement svg) {
        IElement[] images = svg.QuerySelectorAll("image").ToArray();
        if (images.Length != 1 || svg.Children.Any(child => child.LocalName is not ("image" or "title" or "desc"))) return null;
        string? href = images[0].GetAttribute("href") ?? images[0].GetAttribute("xlink:href");
        if (href == null) return null;
        var raster = svg.Owner!.CreateElement("img");
        raster.SetAttribute("src", href);
        if (svg.Id is { Length: > 0 } id) raster.Id = id;
        if (svg.GetAttribute("hidden") is { } hidden) raster.SetAttribute("hidden", hidden);
        if (svg.QuerySelector("title")?.TextContent is { } title) raster.SetAttribute("alt", title);
        svg.Replace(raster);
        return raster;
    }

    private void RewriteAttributes(IElement element, Part part, string? baseHref) {
        bool hidden = element.HasAttribute("hidden");
        if (string.Equals(element.GetAttribute("hidden"), "until-found", StringComparison.OrdinalIgnoreCase))
            omit("AZW3_HIDDEN_APPROXIMATED", "Content hidden until found in EPUB is kept hidden in AZW3.", part.Path);
        foreach (IAttr attribute in element.Attributes.ToArray()) {
            if (attribute.Name.StartsWith("on", StringComparison.OrdinalIgnoreCase)) Script(part.Path);
            if (!RetainedAttributes.Contains(attribute.Name)) element.RemoveAttribute(attribute.Name);
        }
        string css = element.GetAttribute("style") is { } style
            ? styles.Rewrite(style, part.Path, baseHref, inline: true) : "";
        if (hidden) {
            element.SetAttribute("hidden", "hidden");
            css += "display:none!important;";
        }
        if (css.Length == 0) element.RemoveAttribute("style");
        else element.SetAttribute("style", css);
    }

    private void AddLink(IElement element, string href, Part part, string? baseHref) {
        var reference = EpubReference.Resolve(part.Path, baseHref, href);
        if (reference.ContainerPath != null && reference.Query == null) {
            part.Links.Add((element, reference));
        } else if (reference.ExternalUri is { } external && Uri.TryCreate(external, UriKind.Absolute, out Uri? uri) &&
            uri.Scheme is "http" or "https" or "mailto") {
            element.SetAttribute("href", external);
        } else {
            omit("AZW3_LINK_OMITTED", "A link is outside the supported EPUB spine and external-link profile.", part.Path);
        }
    }

    private bool AddImage(IElement element, string src, Part part, string? baseHref) {
        var reference = EpubReference.Resolve(part.Path, baseHref, src);
        if (resources.IsSvg(reference))
            omit("AZW3_SVG_OMITTED", "An external SVG image within the EPUB package was omitted.", part.Path);
        if (resources.Embed(reference, allowFont: false) is not { } target) return false;
        element.SetAttribute("src", target);
        return true;
    }

    private void Script(string path) => omit("AZW3_SCRIPT_OMITTED", "EPUB scripting and event handlers are omitted.", path);

    internal static bool HasToken(string? tokens, string value) =>
        (tokens ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Contains(value, StringComparer.OrdinalIgnoreCase);

    internal sealed class Part(string path, int number, IElement html, IElement head, IElement body) {
        internal string Path { get; } = path;
        internal int Number { get; } = number;
        internal IElement Head { get; } = head;
        internal IElement Body { get; } = body;
        internal Dictionary<string, IElement> Anchors { get; } = new(StringComparer.Ordinal);
        internal List<(IElement Link, EpubReference Target)> Links { get; } = new();
        internal Dictionary<IElement, int> Offsets { get; } = new();
        internal int RawStart { get; set; }
        internal int Insertion { get; private set; }

        internal byte[] Skeleton() {
            string prefix = Formatter.OpenTag(html, false) + Head.ToHtml(Formatter) + Formatter.OpenTag(Body, false);
            Insertion = Utf8.GetByteCount(prefix);
            return Utf8.GetBytes(prefix + Formatter.CloseTag(Body, false) + Formatter.CloseTag(html, false));
        }

        internal byte[] Fragment(CancellationToken token, bool locateAnchors) {
            using var bytes = new MemoryStream();
            foreach (INode child in Body.ChildNodes) Write(child);
            return bytes.Length == 0 ? Utf8.GetBytes("\n") : bytes.ToArray();

            void Write(INode node) {
                token.ThrowIfCancellationRequested();
                if (node is IElement element) {
                    if (locateAnchors && element.HasAttribute("aid")) Offsets.Add(element, (int)bytes.Position);
                    bool empty = HtmlDomElementFacts.IsVoidElement(element.LocalName);
                    Append(bytes, Utf8.GetBytes(Formatter.OpenTag(element, empty)));
                    foreach (INode child in element.ChildNodes) Write(child);
                    if (!empty) Append(bytes, Utf8.GetBytes(Formatter.CloseTag(element, false)));
                } else if (node is IText) {
                    Append(bytes, Utf8.GetBytes(node.ToHtml(Formatter)));
                }
                if (bytes.Length > MobiHeader.MaximumExpandedText)
                    throw new InvalidDataException("An AZW3 chapter exceeds the expanded text limit.");
            }
        }
    }
}
