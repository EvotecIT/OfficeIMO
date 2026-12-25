using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Prepares the document the semantic builder reads: the words a page shows and nothing it hides. Adapters read both
/// the semantic blocks and their source elements, so changes go into the document they share, on a copy.
/// </summary>
internal static class HtmlSemanticVisibleDocument {
    internal static (IHtmlDocument Document, IReadOnlyDictionary<IElement, HtmlComputedStyle> Styles) Create(
        IHtmlDocument document,
        HtmlComputedStyleSet computed,
        HtmlConversionLimits limits) {
        IReadOnlyDictionary<IElement, HtmlComputedStyle> styles = computed.Elements;
        if (document.Body == null) return (document, styles);
        List<IElement> elements = document.All.ToList();
        HtmlGeneratedContentSet? generated = computed.HasPseudoElements
            ? HtmlGeneratedContentResolver.Resolve(document, computed, new HtmlDiagnosticReport(), limits.MaxHtmlDepth ?? int.MaxValue,
                HtmlCounterStyleRegistry.Parse(document, new HtmlRenderOptions()), new HtmlDisclosureState())
            : null;
        var changes = new List<(int Index, Action<IElement> Apply)>();
        var removals = new List<int>();
        for (int index = 0; index < elements.Count; index++) {
            IElement element = elements[index];
            if (!document.Body.Contains(element)) continue;
            // Generated text goes in first: a stray list child may move together with it.
            bool invisible = IsInvisible(element, styles);
            if (invisible && element.ChildNodes.Any(node => node is IText)) changes.Add((index, copy => RemoveWhere(copy.ChildNodes, node => node is IText)));
            int generatedFrom = changes.Count;
            if (generated != null) CollectGeneratedText(element, generated, computed, text => changes.Add((index, text)));
            bool hasGeneratedText = changes.Count > generatedFrom;
            if (HasNoBox(element, styles) || invisible && !hasGeneratedText && element.QuerySelectorAll("*").All(child => IsInvisible(child, styles)))
                removals.Add(index);
            else if (!invisible) CollectChange(element, styles, hasGeneratedText, change => changes.Add((index, change)));
        }
        if (changes.Count == 0 && removals.Count == 0) return (document, styles);

        IHtmlDocument visible = HtmlDocumentParser.CloneDocument(document);
        List<IElement> copies = visible.All.ToList();
        var visibleStyles = new Dictionary<IElement, HtmlComputedStyle>(styles.Count);
        for (int index = 0; index < elements.Count; index++) {
            if (styles.TryGetValue(elements[index], out HtmlComputedStyle? style)) visibleStyles[copies[index]] = style;
        }
        // Hidden elements go first, so that text moved into the list item before it never lands in one of them.
        foreach (int index in removals) copies[index].Remove();
        foreach ((int index, Action<IElement> apply) in changes) apply(copies[index]);
        return (visible, visibleStyles);
    }

    private static void CollectChange(IElement element, IReadOnlyDictionary<IElement, HtmlComputedStyle> styles, bool hasGeneratedText,
        Action<Action<IElement>> add) {
        switch (element.LocalName) {
            case "noscript":
                // The document is read without running scripts, which is when a browser shows this content.
                add(copy => copy.Replace(copy.ChildNodes.ToArray()));
                break;
            case "annotation":
            case "annotation-xml":
                if (element.ParentElement?.LocalName == "semantics") add(copy => copy.Remove());
                break;
            case "progress":
            case "meter":
                if (element.HasChildNodes) add(copy => RemoveWhere(copy.ChildNodes, _ => true));
                break;
            case "svg":
                // A drawing's name stands in for its words only when it has none.
                if (element.QuerySelectorAll("*").Any(child => child.LocalName is "text" or "foreignObject" && !string.IsNullOrWhiteSpace(child.TextContent))
                    && element.QuerySelectorAll("*").Any(IsDrawingDescription)) {
                    add(copy => RemoveWhere(copy.QuerySelectorAll("*"), node => node is IElement child && IsDrawingDescription(child)));
                }
                break;
            case "ul":
            case "ol":
            case "dl":
                if (hasGeneratedText || element.ChildNodes.Any(IsLooseListContent)) add(MoveLooseListContent);
                break;
        }
    }

    private static void CollectGeneratedText(IElement element, HtmlGeneratedContentSet generated, HtmlComputedStyleSet computed,
        Action<Action<IElement>> add) {
        if (generated.TryGet(element, HtmlPseudoElementKind.Before, out string before) && IsReadable(before)
            && IsShown(HtmlPseudoElementKind.Before)) {
            add(copy => copy.InsertBefore(copy.Owner!.CreateTextNode(before), copy.FirstChild));
        }
        if (generated.TryGet(element, HtmlPseudoElementKind.After, out string after) && IsReadable(after)
            && IsShown(HtmlPseudoElementKind.After)) {
            add(copy => copy.AppendChild(copy.Owner!.CreateTextNode(after)));
        }

        bool IsShown(HtmlPseudoElementKind kind) => !computed.TryGetPseudoStyle(element, kind, out HtmlComputedStyle style) || !IsInvisible(style);
    }

    // Icon fonts draw their pictures with private-use characters, which no other font can show.
    private static bool IsReadable(string text) =>
        text.Any(character => !char.IsWhiteSpace(character))
        && !text.Any(character => char.GetUnicodeCategory(character) == System.Globalization.UnicodeCategory.PrivateUse);

    private static bool HasNoBox(IElement element, IReadOnlyDictionary<IElement, HtmlComputedStyle> styles) {
        if (element.LocalName != "noscript" && HtmlGenericDocumentProjector.IsIgnoredElement(element)) return false;
        styles.TryGetValue(element, out HtmlComputedStyle? style);
        string display = (style?.GetValue("display") ?? string.Empty).Trim();
        if (display.Equals("none", StringComparison.OrdinalIgnoreCase)) return true;
        bool hiddenByMarkup = element.HasAttribute("popover") || element.HasAttribute("hidden")
            && !string.Equals(element.GetAttribute("hidden")?.Trim(), "until-found", StringComparison.OrdinalIgnoreCase);
        return hiddenByMarkup && (style == null || !(style.IsSpecifiedValue("display") || style.IsInheritedValue("display")));
    }

    private static bool IsInvisible(IElement element, IReadOnlyDictionary<IElement, HtmlComputedStyle> styles) =>
        styles.TryGetValue(element, out HtmlComputedStyle? style) && IsInvisible(style);

    private static bool IsInvisible(HtmlComputedStyle style) {
        string visibility = style.GetValue("visibility").Trim();
        return visibility.Equals("hidden", StringComparison.OrdinalIgnoreCase) || visibility.Equals("collapse", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsDrawingDescription(IElement element) => element.LocalName is "title" or "desc" or "metadata";

    private static bool IsLooseListContent(INode node) => node switch {
        IText text => !string.IsNullOrWhiteSpace(text.Data),
        IElement element => element.LocalName is not ("li" or "dt" or "dd" or "div" or "br")
            && !HtmlGenericDocumentProjector.IsIgnoredElement(element)
            || element.LocalName == "div" && element.ParentElement?.LocalName != "dl",
        _ => false
    };

    // Text and blocks beside the items are drawn between them, so they continue the item before them. Those ahead of
    // the first item come before the list.
    private static void MoveLooseListContent(IElement list) {
        IElement? item = null;
        IElement? holder = null;
        // Spaces and line breaks move only when they separate content that moves.
        var separators = new List<INode>();
        foreach (INode node in list.ChildNodes.ToArray()) {
            if (!IsLooseListContent(node)) {
                if (node is IElement element && element.LocalName is "li" or "dt" or "dd" or "div") {
                    item = (IElement)node;
                    holder = null;
                    separators.Clear();
                } else if (holder != null && node is IText or IElement { LocalName: "br" }) {
                    separators.Add(node);
                }
                continue;
            }
            if (holder == null) {
                holder = list.Owner!.CreateElement("div");
                if (item != null) item.AppendChild(holder);
                else list.Parent!.InsertBefore(holder, list);
            }
            foreach (INode separator in separators) holder.AppendChild(separator);
            separators.Clear();
            holder.AppendChild(node);
        }
    }

    private static void RemoveWhere(IEnumerable<INode> nodes, Func<INode, bool> predicate) {
        foreach (INode node in nodes.Where(predicate).ToArray()) node.Parent?.RemoveChild(node);
    }
}
