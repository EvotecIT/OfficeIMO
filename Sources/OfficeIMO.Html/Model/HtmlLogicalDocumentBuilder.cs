using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Builds the shared OfficeIMO HTML logical document model from parsed or raw HTML.
/// </summary>
internal static class HtmlLogicalDocumentBuilder {
    private static readonly char[] WhitespaceSeparators = { ' ', '\t', '\r', '\n', '\f' };

    /// <summary>
    /// Parses raw HTML and builds a logical document from the conversion root.
    /// </summary>
    public static HtmlLogicalDocument FromHtml(string html, bool useBodyContentsOnly = true) {
        IHtmlDocument document = HtmlConversionDocument.ParseSourceDocumentForAnalysis(html);
        return FromDocument(document, useBodyContentsOnly);
    }

    /// <summary>
    /// Builds a logical document from an AngleSharp HTML document.
    /// </summary>
    public static HtmlLogicalDocument FromDocument(IHtmlDocument document, bool useBodyContentsOnly = true, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);

        cancellationToken.ThrowIfCancellationRequested();
        INode rootNode = HtmlDocumentParser.GetConversionRoot(document, useBodyContentsOnly);
        var counts = new Dictionary<HtmlLogicalNodeKind, int>();
        var capabilities = new List<string>();
        var accessibleNames = new HtmlAccessibilitySemantics.HtmlAccessibleNameContext();
        HtmlLogicalNode root = Build(rootNode, counts, capabilities, accessibleNames,
            forceRetain: true, cancellationToken)!;
        cancellationToken.ThrowIfCancellationRequested();
        return new HtmlLogicalDocument(root, counts, capabilities);
    }

    private static HtmlLogicalNode? Build(INode source,
        IDictionary<HtmlLogicalNodeKind, int> counts,
        ICollection<string> capabilities,
        HtmlAccessibilitySemantics.HtmlAccessibleNameContext accessibleNames,
        bool forceRetain = false, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!forceRetain && source is IElement sourceElement && IsNonDocumentLogicalElement(sourceElement.TagName)) {
            return null;
        }

        HtmlLogicalNode node = CreateNode(source);

        if (source is IElement element) {
            string accessibleName = HtmlAccessibilitySemantics.GetAccessibleName(
                element,
                includeTextFallback: node.Kind == HtmlLogicalNodeKind.Link,
                accessibleNames);
            node.AccessibleName = accessibleName.Length == 0 ? null : accessibleName;
            foreach (IAttr attribute in element.Attributes) {
                cancellationToken.ThrowIfCancellationRequested();
                node.AddAttribute(attribute.Name, attribute.Value);
            }
        }

        // Text between child elements is kept beside them, so that its position is not lost.
        bool suppressCapturedTextChildren = source is IElement { Children.Length: 0 } && node.Kind == HtmlLogicalNodeKind.Text && node.Text.Length > 0;
        foreach (INode child in source.ChildNodes) {
            cancellationToken.ThrowIfCancellationRequested();
            if (child.NodeType == NodeType.Comment) {
                continue;
            }

            if (suppressCapturedTextChildren && child.NodeType == NodeType.Text) {
                continue;
            }

            HtmlLogicalNode? childNode = Build(child, counts, capabilities, accessibleNames, cancellationToken: cancellationToken);
            if (childNode != null) {
                node.AddChild(childNode);
            } else if (SeparatesText(child)) {
                // The dropped node held no text, but the texts around it must not run together.
                if (node.Children.Count > 0) node.Children[node.Children.Count - 1].SeparatedAfter = true;
                else node.SeparatedBefore = true;
            }
        }

        if (!forceRetain && !ShouldRetain(node)) {
            return null;
        }

        Count(counts, node.Kind);
        foreach (string capability in InferCapabilities(node)) {
            node.AddCapability(capability);
            if (!capabilities.Contains(capability)) {
                capabilities.Add(capability);
            }
        }

        return node;
    }

    private static bool SeparatesText(INode dropped) {
        if (dropped is IText text) return text.Data.Length > 0;
        return dropped is IElement element && !IsNonDocumentLogicalElement(element.TagName) &&
            (IsLineBreak(element) || IsBlockLevel(element) || element.ChildNodes.Any(SeparatesText));
    }

    private static bool IsLineBreak(IElement element) => element.TagName.Equals("br", StringComparison.OrdinalIgnoreCase);

    private static bool IsBlockLevel(IElement element) =>
        HtmlElementDisplay.IsDefaultBlockTag(element.TagName) || element.TagName.ToLowerInvariant() is
            "tr" or "td" or "th" or "thead" or "tbody" or "tfoot" or "caption" or "legend" or "option" or "optgroup";

    // Each SVG text element is drawn at its own position, so its text stands apart from its neighbours.
    private static bool IsSvgText(IElement element) =>
        element.LocalName == "text" && element.NamespaceUri == NamespaceNames.SvgUri;

    private static bool ShouldRetain(HtmlLogicalNode node) {
        return node.Kind != HtmlLogicalNodeKind.Unknown || node.Children.Count > 0 || node.Text.Length > 0;
    }

    private static bool IsNonDocumentLogicalElement(string name) {
        return string.Equals(name, "script", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "style", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "template", StringComparison.OrdinalIgnoreCase);
    }

    private static HtmlLogicalNode CreateNode(INode source) {
        if (source.NodeType == NodeType.Text) {
            string text = NormalizeText(source.TextContent);
            return Separate(new HtmlLogicalNode(text.Length == 0 ? HtmlLogicalNodeKind.Unknown : HtmlLogicalNodeKind.Text, "#text", text),
                source.TextContent, isBlockLevel: false);
        }

        if (source is IHtmlDocument) {
            return new HtmlLogicalNode(HtmlLogicalNodeKind.Document, "#document", string.Empty);
        }

        if (!(source is IElement element)) {
            return new HtmlLogicalNode(HtmlLogicalNodeKind.Unknown, source.NodeName ?? string.Empty, NormalizeText(source.TextContent));
        }

        string name = element.TagName.ToLowerInvariant();
        HtmlLogicalNodeKind kind = MapKind(name, element);
        string capturedText = kind == HtmlLogicalNodeKind.Text
            ? NormalizeText(ReadSeparatedText(element))
            : CaptureText(name, element, kind);
        HtmlLogicalNode node = Separate(new HtmlLogicalNode(kind, name, capturedText),
            kind == HtmlLogicalNodeKind.Text ? element.TextContent : string.Empty, IsBlockLevel(element));
        if (IsSvgText(element)) node.SeparatedBefore = node.SeparatedAfter = true;
        return node;
    }

    private static HtmlLogicalNode Separate(HtmlLogicalNode node, string sourceText, bool isBlockLevel) {
        node.IsBlockLevel = isBlockLevel;
        node.SeparatedBefore = isBlockLevel || sourceText.Length > 0 && WhitespaceSeparators.Contains(sourceText[0]);
        node.SeparatedAfter = isBlockLevel || sourceText.Length > 0 && WhitespaceSeparators.Contains(sourceText[sourceText.Length - 1]);
        return node;
    }

    /// <summary>Reads an element's text with a separator where a line break or block boundary separates it.</summary>
    private static string ReadSeparatedText(IElement element, char separator = ' ') {
        if (element.Children.Length == 0) return element.TextContent;
        var builder = new StringBuilder();
        AppendSeparatedText(element, builder, separator, static _ => true);
        return builder.ToString();
    }

    private static void AppendSeparatedText(INode node, StringBuilder builder, char separator, Func<IElement, bool> include) {
        foreach (INode child in node.ChildNodes) {
            if (child is IText text) {
                builder.Append(text.Data);
            } else if (child is IElement element && !IsNonDocumentLogicalElement(element.TagName) && include(element)) {
                if (IsLineBreak(element)) {
                    builder.Append(separator);
                    continue;
                }
                // Preformatted text already carries its own line structure.
                bool isBlock = separator == ' ' && (IsBlockLevel(element) || IsSvgText(element));
                if (isBlock) builder.Append(separator);
                AppendSeparatedText(element, builder, separator, include);
                if (isBlock) builder.Append(separator);
            }
        }
    }

    private static HtmlLogicalNodeKind MapKind(string name, IElement element) {
        if (HtmlAccessibilitySemantics.TryGetHeadingLevel(element, out _)) {
            return HtmlLogicalNodeKind.Heading;
        }
        if (IsFootnoteDefinition(element)) return HtmlLogicalNodeKind.Footnote;
        if (HtmlAccessibilitySemantics.HasRole(element, "list")) return HtmlLogicalNodeKind.List;
        if (HtmlAccessibilitySemantics.HasRole(element, "listitem")) return HtmlLogicalNodeKind.ListItem;
        if (HtmlAccessibilitySemantics.HasRole(element, "table")) return HtmlLogicalNodeKind.Table;
        if (HtmlAccessibilitySemantics.HasRole(element, "row")) return HtmlLogicalNodeKind.TableRow;
        if (HtmlAccessibilitySemantics.HasRole(element, "cell")
            || HtmlAccessibilitySemantics.HasRole(element, "columnheader")
            || HtmlAccessibilitySemantics.HasRole(element, "rowheader")) {
            return HtmlLogicalNodeKind.TableCell;
        }
        if (HtmlAccessibilitySemantics.HasRole(element, "img")) return HtmlLogicalNodeKind.Image;
        if (HtmlAccessibilitySemantics.HasRole(element, "link")) return HtmlLogicalNodeKind.Link;

        if (name == "body" || name == "main" || name == "article" || name == "section" || name == "aside" || name == "header" || name == "footer") {
            return HtmlLogicalNodeKind.Section;
        }

        if (name.Length == 2 && name[0] == 'h' && name[1] >= '1' && name[1] <= '6') {
            return HtmlLogicalNodeKind.Heading;
        }

        switch (name) {
            case "p":
                return HtmlLogicalNodeKind.Paragraph;
            case "pre":
                return HtmlLogicalNodeKind.Code;
            case "blockquote":
                return HtmlLogicalNodeKind.Quote;
            case "ul":
            case "ol":
            case "dl":
                return HtmlLogicalNodeKind.List;
            case "li":
            case "dt":
            case "dd":
                return HtmlLogicalNodeKind.ListItem;
            case "table":
                return HtmlLogicalNodeKind.Table;
            case "tr":
                return HtmlLogicalNodeKind.TableRow;
            case "td":
            case "th":
                return HtmlLogicalNodeKind.TableCell;
            case "caption":
                return HtmlLogicalNodeKind.TableCaption;
            case "figure":
                return HtmlLogicalNodeKind.Figure;
            case "figcaption":
                return HtmlLogicalNodeKind.Text;
            case "img":
            case "image":
            case "svg":
                return HtmlLogicalNodeKind.Image;
            case "picture":
                return HtmlLogicalNodeKind.Inline;
            case "source":
                return string.Equals(element.ParentElement?.TagName, "picture", StringComparison.OrdinalIgnoreCase)
                    ? HtmlLogicalNodeKind.Image
                    : HtmlLogicalNodeKind.Media;
            case "video":
            case "audio":
            case "track":
                return HtmlLogicalNodeKind.Media;
            case "a":
            case "area":
                return HtmlLogicalNodeKind.Link;
            case "form":
                return HtmlLogicalNodeKind.Form;
            case "input":
            case "select":
            case "textarea":
            case "button":
            case "option":
                return HtmlLogicalNodeKind.FormControl;
            case "title":
            case "meta":
            case "base":
            case "link":
            case "style":
                return HtmlLogicalNodeKind.Metadata;
            case "span":
            case "strong":
            case "em":
            case "b":
            case "i":
            case "u":
            case "small":
            case "sub":
            case "sup":
            case "code":
                return HtmlLogicalNodeKind.Inline;
            default:
                return element.Children.Length == 0 && NormalizeText(element.TextContent).Length > 0
                    ? HtmlLogicalNodeKind.Text
                    : HtmlLogicalNodeKind.Unknown;
        }
    }

    private static string CaptureText(string name, IElement element, HtmlLogicalNodeKind kind) {
        if (kind == HtmlLogicalNodeKind.Heading) return NormalizeText(ReadSeparatedText(element));
        if (kind == HtmlLogicalNodeKind.Code) return NormalizePreformattedText(ReadSeparatedText(element, '\n'));
        if (kind == HtmlLogicalNodeKind.Quote) return NormalizeText(ReadSeparatedText(element));
        if (kind == HtmlLogicalNodeKind.Footnote) return CaptureFootnoteText(element);
        switch (name) {
            case "h1":
            case "h2":
            case "h3":
            case "h4":
            case "h5":
            case "h6":
            case "title":
            case "p":
            case "figcaption":
            case "caption":
            case "label":
                return NormalizeText(ReadSeparatedText(element));
            default:
                return string.Empty;
        }
    }

    private static IEnumerable<string> InferCapabilities(HtmlLogicalNode node) {
        if (!string.IsNullOrWhiteSpace(node.AccessibleName)
            || node.Attributes.ContainsKey("role")
            || node.Attributes.Keys.Any(static key => key.StartsWith("aria-", StringComparison.OrdinalIgnoreCase))) {
            yield return "accessibility";
        }
        if (HasFootnoteSemantic(node)) yield return "footnotes";

        switch (node.Kind) {
            case HtmlLogicalNodeKind.Heading:
                yield return "headings";
                break;
            case HtmlLogicalNodeKind.Code:
                yield return "code";
                break;
            case HtmlLogicalNodeKind.Quote:
                yield return "quotes";
                break;
            case HtmlLogicalNodeKind.Footnote:
                yield return "footnotes";
                break;
            case HtmlLogicalNodeKind.Table:
            case HtmlLogicalNodeKind.TableCell:
            case HtmlLogicalNodeKind.TableCaption:
                yield return "tables";
                break;
            case HtmlLogicalNodeKind.Image:
                yield return "images";
                break;
            case HtmlLogicalNodeKind.Media:
                yield return "media";
                break;
            case HtmlLogicalNodeKind.Form:
            case HtmlLogicalNodeKind.FormControl:
                yield return "forms";
                break;
            case HtmlLogicalNodeKind.Link:
                yield return "links";
                break;
            case HtmlLogicalNodeKind.List:
            case HtmlLogicalNodeKind.ListItem:
                yield return "lists";
                break;
            case HtmlLogicalNodeKind.Figure:
                yield return "figures";
                break;
        }
    }

    private static bool HasFootnoteSemantic(HtmlLogicalNode node) {
        if (node.Attributes.TryGetValue("role", out string? role)
            && (HtmlAccessibilitySemantics.ContainsToken(role, "doc-noteref")
                || HtmlAccessibilitySemantics.ContainsToken(role, "doc-footnote")
                || HtmlAccessibilitySemantics.ContainsToken(role, "doc-endnote")
                || HtmlAccessibilitySemantics.ContainsToken(role, "doc-endnotes")
                || HtmlAccessibilitySemantics.ContainsToken(role, "doc-backlink"))) {
            return true;
        }
        return node.Attributes.TryGetValue("epub:type", out string? epubType)
               && new[] { "noteref", "footnote", "footnotes", "endnote", "endnotes", "rearnote", "rearnotes", "backlink" }
                   .Any(token => HtmlAccessibilitySemantics.ContainsToken(epubType, token));
    }

    private static bool IsFootnoteDefinition(IElement element) =>
        HtmlAccessibilitySemantics.HasRole(element, "doc-footnote")
        || HtmlAccessibilitySemantics.HasRole(element, "doc-endnote")
        || HtmlAccessibilitySemantics.HasEpubType(element, "footnote")
        || HtmlAccessibilitySemantics.HasEpubType(element, "endnote")
        || HtmlAccessibilitySemantics.HasEpubType(element, "rearnote")
        || IsFootnoteCollectionMember(element);

    private static bool IsFootnoteCollectionMember(IElement element) {
        if (!element.TagName.Equals("LI", StringComparison.OrdinalIgnoreCase)) return false;

        string? id = element.Id;
        if (string.IsNullOrWhiteSpace(id)) return false;

        string footnoteId = id!;
        if (!footnoteId.StartsWith("fn:", StringComparison.OrdinalIgnoreCase)
            && !footnoteId.StartsWith("fn-", StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        for (IElement? current = element.ParentElement; current != null; current = current.ParentElement) {
            if (IsFootnoteCollection(current)) return true;
        }
        return false;
    }

    private static bool IsFootnoteCollection(IElement element) =>
        element.HasAttribute("data-footnotes")
        || element.ClassList.Contains("footnotes")
        || element.ClassList.Contains("endnotes")
        || HtmlAccessibilitySemantics.HasEpubType(element, "footnotes")
        || HtmlAccessibilitySemantics.HasEpubType(element, "endnotes")
        || HtmlAccessibilitySemantics.HasEpubType(element, "rearnotes")
        || HtmlAccessibilitySemantics.HasRole(element, "doc-endnotes");

    private static string CaptureFootnoteText(IElement element) {
        var builder = new StringBuilder();
        AppendSeparatedText(element, builder, ' ', static child => !IsBacklink(child));
        return NormalizeText(builder.ToString());
    }

    private static bool IsBacklink(IElement element) =>
        HtmlAccessibilitySemantics.HasRole(element, "doc-backlink")
        || HtmlAccessibilitySemantics.HasEpubType(element, "backlink")
        || element.HasAttribute("data-footnote-backref")
        || element.ClassList.Contains("footnote-backref");

    private static string NormalizePreformattedText(string? text) {
        if (string.IsNullOrEmpty(text)) return string.Empty;
        return text!.Replace("\r\n", "\n").Replace('\r', '\n').Trim('\n');
    }

    private static void Count(IDictionary<HtmlLogicalNodeKind, int> counts, HtmlLogicalNodeKind kind) {
        if (!counts.ContainsKey(kind)) {
            counts[kind] = 0;
        }

        counts[kind]++;
    }

    private static string NormalizeText(string text) {
        if (text.Length == 0) {
            return string.Empty;
        }

        return IsNormalized(text) ? text : string.Join(" ", text.Split(WhitespaceSeparators, StringSplitOptions.RemoveEmptyEntries));
    }

    /// <summary>Whether single spaces between words are the only white space.</summary>
    private static bool IsNormalized(string text) {
        bool afterSpace = true;
        foreach (char character in text) {
            if (character is '\t' or '\r' or '\n' or '\f' || character == ' ' && afterSpace) return false;
            afterSpace = character == ' ';
        }
        return !afterSpace;
    }
}
