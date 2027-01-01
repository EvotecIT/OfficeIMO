using AngleSharp;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using AngleSharp.Html.Parser;
using System.Text;

namespace OfficeIMO.Html;

/// <summary>
/// Native parser and tree helpers for the existing conversion implementation.
/// </summary>
internal static class HtmlDocumentParser {
    // The default configuration builds its element, input type, selector and attribute factories each time it is
    // read. Those factories are read-only once built, so every parse shares one set. Each parse still gets its own
    // browsing context, which owns the mutable state: the selector cache, history and the parser service.
    private static readonly IConfiguration SharedConfigurationWithoutParser = Configuration.Default.Without<IHtmlParser>();

    /// <summary>The nesting accepted for content whose caller has no depth option. Deeper trees cost quadratic parse time.</summary>
    internal const int DefaultMaximumDepth = 1024;

    /// <summary>Creates a parser for one parse that stops with the parser's limit failure below <paramref name="maximumDepth"/> levels.</summary>
    internal static HtmlParser CreateDepthLimitedParser(int maximumDepth) {
        var options = new HtmlParserOptions();
        HtmlParseDepthGuard.Configure(ref options, maximumDepth,
            depth => Dom.HtmlParseLimit.Exceeded(nameof(Dom.HtmlParseOptions.MaxDepth), depth, maximumDepth));
        return new HtmlParser(options);
    }

    private static HtmlParser CreateParser(HtmlParserOptions options) {
        HtmlParser? parser = null;
        // As with new HtmlParser(options), the context's parser service is this parser.
        IBrowsingContext context = BrowsingContext.New(SharedConfigurationWithoutParser.With<IHtmlParser>(_ => parser!));
        parser = new HtmlParser(options, context);
        return parser;
    }

    /// <summary>
    /// Parses an HTML fragment or document into an AngleSharp document.
    /// </summary>
    public static IHtmlDocument ParseDocument(string html) => ParseDocument(html, CancellationToken.None);

    /// <summary>
    /// Parses an HTML fragment or document into an AngleSharp document with cooperative cancellation.
    /// A maximum depth stops the parse with the parser's limit failure once the tree is nested deeper.
    /// </summary>
    public static IHtmlDocument ParseDocument(string html, CancellationToken cancellationToken, int? maximumDepth = null) {
        ArgumentNullException.ThrowIfNull(html);
        cancellationToken.ThrowIfCancellationRequested();
        var parserOptions = new HtmlParserOptions { IsKeepingSourceReferences = true };
        MathMlSourceCapture? sourceCapture = MathMlSourceCapture.Configure(ref parserOptions, html, cancellationToken);
        HtmlParseDepthGuard? depthGuard = null;
        if (maximumDepth is int maximum) {
            depthGuard = HtmlParseDepthGuard.Configure(ref parserOptions, maximum,
                depth => Dom.HtmlParseLimit.Exceeded(nameof(Dom.HtmlParseOptions.MaxDepth), depth, maximum));
        }
        HtmlParser parser = CreateParser(parserOptions);
        string normalized = NormalizeSvgHrefAttributeOrder(html, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        // Without a token to observe, the synchronous parser does the same work without its task machinery.
        IHtmlDocument document = cancellationToken.CanBeCanceled
            ? parser.ParseDocumentAsync(normalized, cancellationToken).GetAwaiter().GetResult()
            : parser.ParseDocument(normalized);
        sourceCapture?.Attach(document.ChildNodes);
        // The document keeps its finished tree builder, whose pooled text buffer is as long as the source.
        // The tree holds its own strings, so the buffer can go back to the pool now.
        ((AngleSharp.Html.Construction.IConstructableDocument)document).Builder?.Dispose();
        depthGuard?.Release();
        RemoveControlCharacters(html, document, cancellationToken);
        return document;
    }

    /// <summary>
    /// Removes control characters from the text. HTML keeps them, but no document format can store them and browsers draw
    /// nothing for them. In content written without escapes, such as comments and scripts, and in attribute values they become
    /// U+FFFD instead, because removing one can join its neighbors to an end tag, a comment end or a script address.
    /// At both ends of an attribute value they are removed, as browsers do for an address.
    /// Only a source that holds one, or a numeric character reference, is searched.
    /// </summary>
    private static void RemoveControlCharacters(string html, INode root, CancellationToken cancellationToken) {
        if (html.IndexOf("&#", StringComparison.Ordinal) < 0 && !HasControlCharacter(html)) return;
        var pending = new Stack<INode>();
        pending.Push(root);
        while (pending.Count != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            INode node = pending.Pop();
            if (node is ICharacterData text) {
                if (HasControlCharacter(text.Data)) {
                    bool escaped = node.NodeType == NodeType.Text && node.ParentElement?.LocalName is not ("script" or "style"
                        or "xmp" or "iframe" or "noembed" or "noframes" or "noscript" or "plaintext");
                    text.Data = WithoutControlCharacters(text.Data, escaped ? null : '\uFFFD');
                }
            } else if (node is IElement element) {
                foreach (IAttr attribute in element.Attributes) {
                    if (HasControlCharacter(attribute.Value)) attribute.Value = WithoutControlCharacters(attribute.Value, '\uFFFD', removeAtEnds: true);
                }
                if (element is IHtmlTemplateElement template) pending.Push(template.Content);
            }
            foreach (INode child in node.ChildNodes) pending.Push(child);
        }
    }

#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> RemovedCharacters = System.Buffers.SearchValues.Create(
        Enumerable.Range(0, char.MaxValue + 1).Select(value => (char)value).Where(IsRemovedCharacter).ToArray());
#endif

    private static bool HasControlCharacter(string value) {
#if NET8_0_OR_GREATER
        return value.AsSpan().ContainsAny(RemovedCharacters);
#else
        foreach (char character in value) if (IsRemovedCharacter(character)) return true;
        return false;
#endif
    }

    private static string WithoutControlCharacters(string value, char? replacement, bool removeAtEnds = false) {
        int start = 0, end = value.Length;
        if (removeAtEnds) {
            while (start < end && value[start] <= ' ') start++;
            while (end > start && value[end - 1] <= ' ') end--;
        }
        var kept = new StringBuilder(value.Length);
        for (int index = 0; index < value.Length; index++) {
            if (!IsRemovedCharacter(value[index])) kept.Append(value[index]);
            else if (replacement.HasValue && index >= start && index < end) kept.Append(replacement.Value);
        }
        return kept.ToString();
    }

    private static bool IsRemovedCharacter(char value) => value < ' ' ? value is not ('\t' or '\n' or '\r' or '\f')
        : value >= '\u007F' && (value <= '\u009F' || value >= '\uFFFE');

    /// <summary>Parses an HTML fragment using the supplied element and its ancestors as context.</summary>
    public static HtmlFragmentParseResult ParseFragment(string html, IElement contextElement, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(html);
        ArgumentNullException.ThrowIfNull(contextElement);
        cancellationToken.ThrowIfCancellationRequested();
        var parserOptions = new HtmlParserOptions { IsKeepingSourceReferences = true };
        MathMlSourceCapture? sourceCapture = MathMlSourceCapture.Configure(ref parserOptions, html, cancellationToken);
        HtmlParser parser = CreateParser(parserOptions);
        bool textContext = IsHtmlFragmentTextContext(contextElement);
        string normalized = textContext ? html : NormalizeSvgHrefAttributeOrder(html, cancellationToken);
        // Inert text contexts must use fragment tokenization: a wrapper start tag would
        // discard a leading newline and make a matching end tag close the context.
        if (!textContext && RequiresContextEnvelope(contextElement)) {
            return ParseFragmentWithContextEnvelope(normalized, contextElement, cancellationToken);
        }
        INodeList nodes = parser.ParseFragment(normalized, contextElement);
        sourceCapture?.Attach(nodes);
        cancellationToken.ThrowIfCancellationRequested();
        return new HtmlFragmentParseResult(nodes.ToArray(), 0);
    }

    private static bool IsHtmlFragmentTextContext(IElement contextElement) =>
        contextElement.NamespaceUri == OfficeIMO.Html.Dom.HtmlElement.HtmlNamespace
        && contextElement.LocalName is "title" or "textarea" or "style" or "xmp" or "iframe"
            or "noembed" or "noframes" or "script" or "plaintext";

    private static bool RequiresContextEnvelope(IElement contextElement) =>
        !string.Equals(contextElement.NamespaceUri, OfficeIMO.Html.Dom.HtmlElement.HtmlNamespace, StringComparison.Ordinal)
        || contextElement.Ancestors<IElement>().Any(element =>
            string.Equals(element.NamespaceUri, OfficeIMO.Html.Dom.HtmlElement.HtmlNamespace, StringComparison.Ordinal)
            && string.Equals(element.LocalName, "form", StringComparison.Ordinal));

    private static HtmlFragmentParseResult ParseFragmentWithContextEnvelope(
        string html,
        IElement contextElement,
        CancellationToken cancellationToken) {
        const string MarkerName = "data-officeimo-fragment-wrapper";
        string markerValue = Guid.NewGuid().ToString("N");
        List<IElement> chain = ContextChain(contextElement);
        var mode = ((AngleSharp.Html.Construction.IConstructableDocument)contextElement.Owner!).QuirksMode;
        string doctype = mode == QuirksMode.On ? string.Empty
            : mode == QuirksMode.Limited ? "<!DOCTYPE HTML PUBLIC \"-//W3C//DTD HTML 4.01 Transitional//EN\" \"http://www.w3.org/TR/html4/loose.dtd\">"
            : "<!doctype html>";
        var prefix = new StringBuilder(doctype).Append("<html ")
            .Append(MarkerName).Append("=\"").Append(markerValue).Append("\"><head ")
            .Append(MarkerName).Append("=\"").Append(markerValue).Append("\"></head><body ")
            .Append(MarkerName).Append("=\"").Append(markerValue).Append("\">");
        foreach (IElement element in chain) {
            cancellationToken.ThrowIfCancellationRequested();
            string name = element.NodeName;
            prefix.Append('<').Append(name);
            foreach (IAttr attribute in element.Attributes) {
                if (string.Equals(attribute.Name, MarkerName, StringComparison.OrdinalIgnoreCase)) continue;
                prefix.Append(' ').Append(attribute.Name).Append("=\"")
                    .Append(System.Net.WebUtility.HtmlEncode(attribute.Value)).Append('"');
            }
            prefix.Append(' ').Append(MarkerName).Append("=\"").Append(markerValue).Append('"');
            prefix.Append('>');
        }
        int sourceIndexOffset = prefix.Length;
        var documentSource = new StringBuilder(prefix.Length + html.Length)
            .Append(prefix)
            .Append(html);
        IHtmlDocument parsed = ParseDocument(documentSource.ToString(), cancellationToken);
        List<INode> fragmentNodes = CollectOutsideWrappers(parsed, MarkerName, markerValue, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return new HtmlFragmentParseResult(fragmentNodes, sourceIndexOffset);
    }

    private static List<INode> CollectOutsideWrappers(
        INode root,
        string markerName,
        string markerValue,
        CancellationToken cancellationToken) {
        var result = new List<INode>();
        var pending = new Stack<IEnumerator<INode>>();
        pending.Push(root.ChildNodes.GetEnumerator());
        while (pending.Count != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            IEnumerator<INode> children = pending.Peek();
            if (!children.MoveNext()) {
                children.Dispose();
                pending.Pop();
                continue;
            }
            INode child = children.Current;
            if (child is IDocumentType) continue;
            if (child is IElement element
                && string.Equals(element.GetAttribute(markerName), markerValue, StringComparison.Ordinal)) {
                INode wrapperContents = element is IHtmlTemplateElement template
                    ? template.Content
                    : child;
                pending.Push(wrapperContents.ChildNodes.GetEnumerator());
                continue;
            }
            result.Add(child);
        }
        return result;
    }

    private static List<IElement> ContextChain(IElement contextElement) {
        IElement? boundary = null;
        IElement? foreignBoundary = null;
        for (IElement? current = contextElement; current != null; current = current.ParentElement) {
            if (string.Equals(current.NamespaceUri, OfficeIMO.Html.Dom.HtmlElement.HtmlNamespace, StringComparison.Ordinal)
                && string.Equals(current.LocalName, "form", StringComparison.Ordinal)) {
                boundary = current;
                break;
            }
            if (foreignBoundary == null
                && !string.Equals(current.NamespaceUri, OfficeIMO.Html.Dom.HtmlElement.HtmlNamespace, StringComparison.Ordinal)
                && (string.Equals(current.LocalName, "svg", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(current.LocalName, "math", StringComparison.OrdinalIgnoreCase))) {
                foreignBoundary = current;
            }
        }
        boundary ??= foreignBoundary;
        if (boundary == null) throw new NotSupportedException("Contextual fragment reconstruction requires an ancestor form, SVG root or MathML root.");

        var chain = new List<IElement>();
        for (IElement? current = contextElement; current != null; current = current.ParentElement) {
            chain.Add(current);
            if (ReferenceEquals(current, boundary)) break;
        }
        chain.Reverse();
        return chain;
    }

    internal readonly struct HtmlFragmentParseResult {
        internal HtmlFragmentParseResult(IReadOnlyList<INode> nodes, int sourceIndexOffset) {
            Nodes = nodes;
            SourceIndexOffset = sourceIndexOffset;
        }
        internal IReadOnlyList<INode> Nodes { get; }
        internal int SourceIndexOffset { get; }
    }

    internal static string? GetExactAttributeValue(IElement element, string name) =>
        GetExactAttribute(element, name)?.Value;

    internal static string GetQualifiedAttributeName(IAttr attribute) {
        if (!string.IsNullOrEmpty(attribute.Prefix)) return attribute.Prefix + ":" + attribute.LocalName;
        if (attribute.Name.IndexOf(':') >= 0) return attribute.Name;
        // The provider can retain the reserved namespace but expose a null
        // prefix for parser-adjusted foreign attributes. Recreate that prefix
        // before HTML serialization, which otherwise drops the namespace.
        return attribute.NamespaceUri switch {
            "http://www.w3.org/1999/xlink" => "xlink:" + attribute.LocalName,
            "http://www.w3.org/XML/1998/namespace" => "xml:" + attribute.LocalName,
            "http://www.w3.org/2000/xmlns/" when attribute.LocalName != "xmlns" => "xmlns:" + attribute.LocalName,
            _ => attribute.Name
        };
    }

    internal static IAttr? GetExactAttribute(IElement element, string name) {
        bool xlink = name.StartsWith("xlink:", StringComparison.OrdinalIgnoreCase);
        string localName = xlink ? name.Substring("xlink:".Length) : name;
        const string xlinkNamespace = "http://www.w3.org/1999/xlink";
        return element.Attributes.FirstOrDefault(attribute =>
            string.Equals(attribute.LocalName, localName, StringComparison.OrdinalIgnoreCase) &&
            (xlink
                ? string.Equals(attribute.NamespaceUri, xlinkNamespace, StringComparison.Ordinal) ||
                  (string.IsNullOrEmpty(attribute.NamespaceUri) && string.Equals(attribute.Prefix, "xlink", StringComparison.OrdinalIgnoreCase))
                : string.IsNullOrEmpty(attribute.Prefix) && string.IsNullOrEmpty(attribute.NamespaceUri)));
    }

    private static string NormalizeSvgHrefAttributeOrder(string html, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (html.IndexOf("xlink:href", StringComparison.OrdinalIgnoreCase) < 0) return html;
        var replacements = new List<(int Start, int Length, string Value)>();
        var openElements = new List<SourceElement>();
        var lastOpenByName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var attributes = new List<HtmlSourceAttribute>();
        int cursor = 0;
        while (cursor < html.Length - 1) {
            cancellationToken.ThrowIfCancellationRequested();
            int markup = html.IndexOf('<', cursor);
            if (markup < 0 || markup == html.Length - 1) break;
            if (StartsWithOrdinal(html, markup, "<!--")) {
                int commentEnd = FindCommentEnd(html, markup + 4);
                cursor = commentEnd < 0 ? html.Length : commentEnd;
                continue;
            }
            if (StartsWithOrdinal(html, markup, "<![CDATA[") &&
                openElements.Count > 0 && openElements[openElements.Count - 1].Namespace != SourceNamespace.Html) {
                // Only foreign content has CDATA sections; elsewhere this is a bogus comment ending at '>'.
                int cdataEnd = html.IndexOf("]]>", markup + 9, StringComparison.Ordinal);
                cursor = cdataEnd < 0 ? html.Length : cdataEnd + 3;
                continue;
            }
            int nameStart = markup + 1;
            if (html[nameStart] is '!' or '?') {
                int declarationEnd = html.IndexOf('>', nameStart + 1);
                cursor = declarationEnd < 0 ? html.Length : declarationEnd + 1;
                continue;
            }
            if (html[nameStart] == '/') {
                int closingNameStart = nameStart + 1;
                int closingNameEnd = FindTagNameEnd(html, closingNameStart);
                string closingName = html.Substring(closingNameStart, closingNameEnd - closingNameStart);
                if (lastOpenByName.TryGetValue(closingName, out int matchingIndex)) {
                    while (openElements.Count > matchingIndex) {
                        PopOpenElement(openElements, lastOpenByName);
                    }
                }
                int closingEnd = HtmlSourceTagScanner.ScanAttributes(html, closingNameEnd, attributes, out _, cancellationToken);
                cursor = closingEnd < 0 ? html.Length : closingEnd + 1;
                continue;
            }
            if (!IsAsciiLetter(html[nameStart])) {
                cursor = nameStart;
                continue;
            }
            int nameEnd = FindTagNameEnd(html, nameStart + 1);
            string tagName = html.Substring(nameStart, nameEnd - nameStart);
            int tagEnd = HtmlSourceTagScanner.ScanAttributes(html, nameEnd, attributes, out bool selfClosing, cancellationToken);
            if (tagEnd < 0) break;
            if (ChildNamespace(openElements) != SourceNamespace.Html && IsForeignContentHtmlBreakout(tagName)) {
                while (openElements.Count > 0 && ChildNamespace(openElements) != SourceNamespace.Html) {
                    PopOpenElement(openElements, lastOpenByName);
                }
            }
            SourceNamespace elementNamespace = ChildNamespace(openElements, tagName);
            if (elementNamespace == SourceNamespace.Svg &&
                (tagName.Equals("image", StringComparison.OrdinalIgnoreCase) ||
                tagName.Equals("feimage", StringComparison.OrdinalIgnoreCase) ||
                tagName.Equals("use", StringComparison.OrdinalIgnoreCase) ||
                tagName.Equals("script", StringComparison.OrdinalIgnoreCase))) {
                AddXlinkHrefFirstReplacement(html, attributes, replacements);
            }
            bool childrenUseHtml = elementNamespace == SourceNamespace.Html ||
                IsHtmlIntegrationPoint(html, attributes, tagName, elementNamespace);
            if (!selfClosing && !(elementNamespace == SourceNamespace.Html && IsHtmlVoidElement(tagName))) {
                int previousSameNameIndex = lastOpenByName.TryGetValue(tagName, out int previous) ? previous : -1;
                lastOpenByName[tagName] = openElements.Count;
                openElements.Add(new SourceElement(tagName, elementNamespace, childrenUseHtml, previousSameNameIndex));
            }
            cursor = tagEnd + 1;
            if (elementNamespace == SourceNamespace.Html && tagName.Equals("plaintext", StringComparison.OrdinalIgnoreCase)) break;
            if (IsRawTextOrRcDataElement(tagName) &&
                (elementNamespace == SourceNamespace.Html ||
                 tagName.Equals("script", StringComparison.OrdinalIgnoreCase) ||
                 tagName.Equals("style", StringComparison.OrdinalIgnoreCase))) {
                int rawTextEnd = HtmlRawTextScanner.FindClosingTag(html, cursor, tagName);
                if (rawTextEnd < 0) break;
                cursor = rawTextEnd;
            }
        }
        if (replacements.Count == 0) return html;
        var output = new StringBuilder(html);
        foreach ((int start, int length, string value) in replacements.OrderByDescending(item => item.Start)) {
            cancellationToken.ThrowIfCancellationRequested();
            output.Remove(start, length).Insert(start, value);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return output.ToString();
    }

    /// <summary>
    /// Moves the effective <c>xlink:href</c> ahead of the effective plain <c>href</c> so the
    /// provider keeps both. Every other attribute, including later duplicates, keeps its order.
    /// </summary>
    private static void AddXlinkHrefFirstReplacement(
        string html,
        List<HtmlSourceAttribute> attributes,
        List<(int Start, int Length, string Value)> replacements) {
        int hrefIndex = HtmlSourceTagScanner.FindAttribute(html, attributes, "href");
        int xlinkIndex = HtmlSourceTagScanner.FindAttribute(html, attributes, "xlink:href");
        if (hrefIndex < 0 || xlinkIndex < 0 || hrefIndex > xlinkIndex) return;
        HtmlSourceAttribute href = attributes[hrefIndex];
        HtmlSourceAttribute xlink = attributes[xlinkIndex];
        // A space in place of the moved attribute keeps its neighbours apart. If the next
        // significant character is '=', removing the attribute would hand that value to the
        // preceding name, so such input is left for the provider unchanged.
        int next = xlink.End;
        while (next < html.Length && IsAsciiWhitespace(html[next])) next++;
        if (next < html.Length && html[next] == '=') return;
        // "xlink:href=" with no value before '>' moves as an explicit empty value, so the
        // text that follows it after the move cannot become its unquoted value.
        string xlinkText = xlink.ValueStart >= 0 && xlink.ValueStart == xlink.End
            ? html.Substring(xlink.NameStart, xlink.NameEnd - xlink.NameStart) + "=\"\""
            : html.Substring(xlink.NameStart, xlink.End - xlink.NameStart);
        string between = html.Substring(href.NameStart, xlink.NameStart - href.NameStart);
        replacements.Add((href.NameStart, xlink.End - href.NameStart, xlinkText + " " + between + " "));
    }

    private static int FindCommentEnd(string html, int contentStart) {
        // "<!-->" and "<!--->" close immediately; otherwise "-->" or "--!>" closes the comment.
        if (StartsWithOrdinal(html, contentStart, ">")) return contentStart + 1;
        if (StartsWithOrdinal(html, contentStart, "->")) return contentStart + 2;
        int dashes = contentStart;
        while ((dashes = html.IndexOf("--", dashes, StringComparison.Ordinal)) >= 0) {
            if (StartsWithOrdinal(html, dashes + 2, ">")) return dashes + 3;
            if (StartsWithOrdinal(html, dashes + 2, "!>")) return dashes + 4;
            dashes++;
        }
        return -1;
    }

    private static bool StartsWithOrdinal(string value, int offset, string prefix) =>
        offset <= value.Length - prefix.Length && string.CompareOrdinal(value, offset, prefix, 0, prefix.Length) == 0;

    private static int FindTagNameEnd(string html, int start) {
        int index = start;
        while (index < html.Length && html[index] != '>' && html[index] != '/' && !IsAsciiWhitespace(html[index])) index++;
        return index;
    }

    private static void PopOpenElement(List<SourceElement> elements, Dictionary<string, int> lastOpenByName) {
        int last = elements.Count - 1;
        SourceElement element = elements[last];
        elements.RemoveAt(last);
        if (element.PreviousSameNameIndex < 0) lastOpenByName.Remove(element.Name);
        else lastOpenByName[element.Name] = element.PreviousSameNameIndex;
    }

    private static SourceNamespace ChildNamespace(List<SourceElement> elements, string? tagName = null) {
        if (elements.Count == 0 || elements[elements.Count - 1].ChildrenUseHtml) {
            if (tagName?.Equals("svg", StringComparison.OrdinalIgnoreCase) == true) return SourceNamespace.Svg;
            if (tagName?.Equals("math", StringComparison.OrdinalIgnoreCase) == true) return SourceNamespace.MathMl;
            return SourceNamespace.Html;
        }
        return elements[elements.Count - 1].Namespace;
    }

    private static bool IsHtmlIntegrationPoint(
        string html,
        List<HtmlSourceAttribute> attributes,
        string tagName,
        SourceNamespace elementNamespace) {
        if (elementNamespace == SourceNamespace.Svg) {
            return tagName.Equals("foreignObject", StringComparison.OrdinalIgnoreCase) ||
                tagName.Equals("desc", StringComparison.OrdinalIgnoreCase) ||
                tagName.Equals("title", StringComparison.OrdinalIgnoreCase);
        }
        if (elementNamespace != SourceNamespace.MathMl) return false;
        if (tagName.Equals("mi", StringComparison.OrdinalIgnoreCase) ||
            tagName.Equals("mo", StringComparison.OrdinalIgnoreCase) ||
            tagName.Equals("mn", StringComparison.OrdinalIgnoreCase) ||
            tagName.Equals("ms", StringComparison.OrdinalIgnoreCase) ||
            tagName.Equals("mtext", StringComparison.OrdinalIgnoreCase)) {
            return true;
        }
        if (!tagName.Equals("annotation-xml", StringComparison.OrdinalIgnoreCase)) return false;

        int encodingIndex = HtmlSourceTagScanner.FindAttribute(html, attributes, "encoding");
        if (encodingIndex < 0) return false;
        string value = System.Net.WebUtility.HtmlDecode(attributes[encodingIndex].Value(html)).Trim();
        return value.Equals("text/html", StringComparison.OrdinalIgnoreCase) ||
            value.Equals("application/xhtml+xml", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsForeignContentHtmlBreakout(string tagName) => tagName.ToLowerInvariant() is
        "b" or "big" or "blockquote" or "body" or "br" or "center" or "code" or "dd" or "div" or "dl" or
        "dt" or "em" or "embed" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6" or "head" or "hr" or
        "i" or "img" or "li" or "listing" or "menu" or "meta" or "nobr" or "ol" or "p" or "pre" or
        "ruby" or "s" or "small" or "span" or "strong" or "strike" or "sub" or "sup" or "table" or "tt" or
        "u" or "ul" or "var";

    private static bool IsHtmlVoidElement(string tagName) => tagName.ToLowerInvariant() is
        "area" or "base" or "br" or "col" or "embed" or "hr" or "img" or "input" or "link" or "meta" or
        "source" or "track" or "wbr";

    private static bool IsRawTextOrRcDataElement(string tagName) => tagName.ToLowerInvariant() is
        "script" or "style" or "xmp" or "iframe" or "noembed" or "noframes" or "textarea" or "title";

    private enum SourceNamespace { Html, Svg, MathMl }

    private readonly struct SourceElement {
        internal SourceElement(string name, SourceNamespace @namespace, bool childrenUseHtml, int previousSameNameIndex) {
            Name = name;
            Namespace = @namespace;
            ChildrenUseHtml = childrenUseHtml;
            PreviousSameNameIndex = previousSameNameIndex;
        }

        internal string Name { get; }
        internal int PreviousSameNameIndex { get; }
        internal SourceNamespace Namespace { get; }
        internal bool ChildrenUseHtml { get; }
    }

    private static bool IsAsciiLetter(char value) => value is >= 'A' and <= 'Z' or >= 'a' and <= 'z';
    private static bool IsAsciiWhitespace(char value) => value is '\t' or '\n' or '\f' or '\r' or ' ';

    /// <summary>
    /// Creates a deep DOM clone so a target adapter can safely apply local transformations without reparsing text.
    /// </summary>
    public static IHtmlDocument CloneDocument(IHtmlDocument document, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        var clone = document.Clone(true) as IHtmlDocument
            ?? throw new InvalidOperationException("The HTML DOM implementation did not produce a document clone.");
        NativeFormState.CopyTree(document, clone, cancellationToken);
        return clone;
    }

    /// <summary>Drops the source position of every element, as a clone does. Each one keeps the tokens of its tag.</summary>
    internal static void ReleaseSourcePositions(IHtmlDocument document) {
        var elements = new HtmlElementWalk(document);
        while (elements.Next() is { } element) {
            if (element is Element parsed) parsed.SourceReference = null;
        }
    }

    /// <summary>
    /// Resolves the effective base URI from a parsed document and optional caller-provided fallback.
    /// </summary>
    // The first HTML <base href> in document order, as the base[href] selector finds it.
    private static IElement? FindFirstHtmlBaseElementWithHref(IHtmlDocument document) {
        var elements = new HtmlElementWalk(document);
        while (elements.Next() is { } element) {
            if (element.Attributes.Length > 0
                && element.LocalName.Equals("base", StringComparison.OrdinalIgnoreCase)
                && element.HasAttribute("href")
                && string.Equals(element.NamespaceUri, "http://www.w3.org/1999/xhtml", StringComparison.Ordinal)) {
                return element;
            }
        }

        return null;
    }

    public static Uri? ResolveEffectiveBaseUri(IHtmlDocument document, Uri? fallbackBaseUri) {
        if (document == null) {
            return fallbackBaseUri;
        }

        IElement? baseElement = FindFirstHtmlBaseElementWithHref(document);
        string? rawBaseHref = baseElement?.GetAttribute("href");
        if (rawBaseHref == null) {
            return fallbackBaseUri;
        }

        string baseHref = HtmlWebAddress.Read(rawBaseHref, fallbackBaseUri);
        if (baseHref.Length == 0) {
            return fallbackBaseUri;
        }

        if (baseHref.StartsWith("//", StringComparison.Ordinal)) {
            return ResolveProtocolRelativeBaseUri(baseHref, fallbackBaseUri);
        }

        if (fallbackBaseUri != null && Uri.TryCreate(fallbackBaseUri, baseHref, out var resolvedFromFallback)) {
            return resolvedFromFallback;
        }

        if (!Uri.TryCreate(baseHref, UriKind.Absolute, out var absoluteBaseUri)) {
            return fallbackBaseUri;
        }

        // Uri treats rooted POSIX paths such as "/assets/" as file URIs. In HTML they are
        // origin-relative references and require a caller/page URI before they can be absolute.
        return absoluteBaseUri.IsFile
               && !baseHref.StartsWith(Uri.UriSchemeFile + ":", StringComparison.OrdinalIgnoreCase)
            ? fallbackBaseUri
            : absoluteBaseUri;
    }

    private static Uri? ResolveProtocolRelativeBaseUri(string baseHref, Uri? fallbackBaseUri) {
        string scheme = fallbackBaseUri != null
                        && (fallbackBaseUri.Scheme.Equals(Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase)
                            || fallbackBaseUri.Scheme.Equals(Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
            ? fallbackBaseUri.Scheme
            : Uri.UriSchemeHttps;

        return Uri.TryCreate(scheme + ":" + baseHref, UriKind.Absolute, out var resolved)
            ? resolved
            : fallbackBaseUri;
    }

    /// <summary>
    /// Returns the document node that should be used as a converter traversal root.
    /// </summary>
    public static INode GetConversionRoot(IHtmlDocument document, bool useBodyContentsOnly) {
        ArgumentNullException.ThrowIfNull(document);
        return useBodyContentsOnly && document.Body != null
            ? document.Body
            : (INode?)document.DocumentElement ?? document;
    }
}
