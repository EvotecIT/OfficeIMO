using System.Text;
using AngleSharp.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlContentSafety {
    /// <summary>
    /// Reads the text of a node with a line break where a line break element, block or table cell separates words. The text
    /// content of the node runs those words together.
    /// </summary>
    private static string ReadLines(INode root, IReadOnlyDictionary<IElement, HtmlComputedStyle> styles, bool directTextOnly) {
        var text = new StringBuilder();
        // An empty entry marks the end of a block.
        var pending = new Stack<INode?>();
        PushChildren(root);
        while (pending.Count > 0) {
            INode? node = pending.Pop();
            if (node == null) {
                text.Append('\n');
            } else if (node is IText value) {
                text.Append(value.Data);
            } else if (node is IElement element) {
                if (SeparatesWords(element, styles)) {
                    text.Append('\n');
                    if (!directTextOnly && element.HasChildNodes) pending.Push(null);
                }
                if (!directTextOnly) PushChildren(element);
            }
        }
        return text.ToString();

        void PushChildren(INode parent) {
            for (INode? child = parent.LastChild; child != null; child = child.PreviousSibling) pending.Push(child);
        }
    }

    private static bool SeparatesWords(IElement element, IReadOnlyDictionary<IElement, HtmlComputedStyle> styles) {
        if (element.LocalName is "br" or "option") return true;
        string display = styles.TryGetValue(element, out HtmlComputedStyle? style) && style.IsSpecifiedValue("display")
            ? style.GetValue("display").Trim().ToLowerInvariant() : string.Empty;
        if (display is "" or "none") return HtmlElementDisplay.IsDefaultBlockTag(element.LocalName) || element.LocalName is "tr" or "td" or "th" or "caption";
        return display != "contents" && !display.StartsWith("inline", StringComparison.Ordinal);
    }
}
