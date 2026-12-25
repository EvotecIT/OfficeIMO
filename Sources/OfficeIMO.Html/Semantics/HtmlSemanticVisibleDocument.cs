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
        for (int index = 0; index < elements.Count; index++) {
            IElement element = elements[index];
            if (!document.Body.Contains(element)) continue;
            // Generated text goes in first: a stray list child may move together with it.
            if (generated != null) CollectGeneratedText(element, generated, text => changes.Add((index, text)));
            CollectChange(element, styles, change => changes.Add((index, change)));
        }
        if (changes.Count == 0) return (document, styles);

        IHtmlDocument visible = HtmlDocumentParser.CloneDocument(document);
        List<IElement> copies = visible.All.ToList();
        var visibleStyles = new Dictionary<IElement, HtmlComputedStyle>(styles.Count);
        for (int index = 0; index < elements.Count; index++) {
            if (styles.TryGetValue(elements[index], out HtmlComputedStyle? style)) visibleStyles[copies[index]] = style;
        }
        foreach ((int index, Action<IElement> apply) in changes) apply(copies[index]);
        return (visible, visibleStyles);
    }

    private static void CollectChange(IElement element, IReadOnlyDictionary<IElement, HtmlComputedStyle> styles, Action<Action<IElement>> add) {
        if (HasNoBox(element, styles)) {
            add(copy => copy.Remove());
            return;
        }
        if (IsInvisible(element, styles)) {
            if (element.QuerySelectorAll("*").All(child => IsInvisible(child, styles))) add(copy => copy.Remove());
            else add(copy => RemoveWhere(copy.ChildNodes, node => node is IText));
            return;
        }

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
                if (element.ChildNodes.Any(IsLooseListContent)) add(MoveLooseListContent);
                break;
        }
    }

    private static void CollectGeneratedText(IElement element, HtmlGeneratedContentSet generated, Action<Action<IElement>> add) {
        if (generated.TryGet(element, HtmlPseudoElementKind.Before, out string before) && IsReadable(before)) {
            add(copy => copy.InsertBefore(copy.Owner!.CreateTextNode(before), copy.FirstChild));
        }
        if (generated.TryGet(element, HtmlPseudoElementKind.After, out string after) && IsReadable(after)) {
            add(copy => copy.AppendChild(copy.Owner!.CreateTextNode(after)));
        }
    }

    // Icon fonts draw their pictures with private-use characters, which no other font can show.
    private static bool IsReadable(string text) =>
        text.Any(character => !char.IsWhiteSpace(character))
        && !text.Any(character => char.GetUnicodeCategory(character) == System.Globalization.UnicodeCategory.PrivateUse);

    private static bool HasNoBox(IElement element, IReadOnlyDictionary<IElement, HtmlComputedStyle> styles) {
        if (HtmlGenericDocumentProjector.IsIgnoredElement(element)) return false;
        styles.TryGetValue(element, out HtmlComputedStyle? style);
        string display = (style?.GetValue("display") ?? string.Empty).Trim();
        if (display.Equals("none", StringComparison.OrdinalIgnoreCase)) return true;
        bool hiddenByMarkup = element.HasAttribute("popover") || element.HasAttribute("hidden")
            && !string.Equals(element.GetAttribute("hidden")?.Trim(), "until-found", StringComparison.OrdinalIgnoreCase);
        return hiddenByMarkup && (style == null || !(style.IsSpecifiedValue("display") || style.IsInheritedValue("display")));
    }

    private static bool IsInvisible(IElement element, IReadOnlyDictionary<IElement, HtmlComputedStyle> styles) {
        string visibility = (styles.TryGetValue(element, out HtmlComputedStyle? style) ? style.GetValue("visibility") : string.Empty).Trim();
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
        foreach (INode node in list.ChildNodes.ToArray()) {
            if (!IsLooseListContent(node)) {
                if (node is IElement element && element.LocalName is "li" or "dt" or "dd" or "div") {
                    item = (IElement)node;
                    holder = null;
                }
                continue;
            }
            if (holder == null) {
                holder = list.Owner!.CreateElement("div");
                if (item != null) item.AppendChild(holder);
                else list.Parent!.InsertBefore(holder, list);
            }
            holder.AppendChild(node);
        }
    }

    private static void RemoveWhere(IEnumerable<INode> nodes, Func<INode, bool> predicate) {
        foreach (INode node in nodes.Where(predicate).ToArray()) node.Parent?.RemoveChild(node);
    }
}
