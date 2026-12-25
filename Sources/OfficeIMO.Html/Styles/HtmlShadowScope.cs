using System.Text;
using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Marks on composed shadow content that keep page styles out of a shadow tree and its own styles inside it.
/// </summary>
internal static class HtmlShadowScope {
    /// <summary>The shadow tree an element or a style element belongs to.</summary>
    internal const string TreeAttribute = "data-officeimo-shadow-tree";
    private const string HostAttribute = "data-officeimo-shadow-host";
    private const string SlottedAttribute = "data-officeimo-shadow-slotted";

    internal static void MarkHost(IElement host, string scope) => host.SetAttribute(HostAttribute, scope);

    internal static void MarkSlotted(IElement element, string scope) =>
        element.SetAttribute(SlottedAttribute, element.GetAttribute(SlottedAttribute) is { Length: > 0 } existing ? existing + " " + scope : scope);

    /// <summary>Whether a rule may select elements of another tree: the host or nodes placed into its slots.</summary>
    internal static bool SelectsAcrossTrees(string selector) =>
        selector.IndexOf(HostAttribute, StringComparison.OrdinalIgnoreCase) >= 0 || selector.IndexOf(SlottedAttribute, StringComparison.OrdinalIgnoreCase) >= 0;

    /// <summary>
    /// Rewrites the shadow selectors of a stylesheet to the marks. They get no specificity, because page rules override
    /// what a shadow tree says about its host and slotted nodes.
    /// </summary>
    internal static string RewriteSelectors(string css, string scope) {
        string host = "[" + HostAttribute + "~=\"" + scope + "\"]", slotted = "[" + SlottedAttribute + "~=\"" + scope + "\"]";
        var result = new StringBuilder(css.Length + 64);
        for (int index = 0; index < css.Length;) {
            char current = css[index];
            int end = current is '"' or '\'' ? EndOfString(css, index)
                : current == '/' && index + 1 < css.Length && css[index + 1] == '*' ? EndOfComment(css, index)
                : index;
            if (end > index) {
                result.Append(css, index, end - index);
                index = end;
            } else if (current == ':' && TryReadFunction(css, index, "::slotted", out string argument, out end)) {
                // Slots are replaced by their nodes, so a slot named before the function no longer exists.
                int length = result.Length;
                while (length > 0 && !char.IsWhiteSpace(result[length - 1]) && ",{}>+~;/".IndexOf(result[length - 1]) < 0) length--;
                result.Length = length;
                result.Append(":where(").Append(slotted).Append(":is(").Append(argument).Append("))");
                index = end;
            } else if (current == ':' && TryReadFunction(css, index, ":host-context", out argument, out end)) {
                result.Append(":where(:is(").Append(argument).Append(") ").Append(host).Append(',').Append(host).Append(":is(").Append(argument).Append("))");
                index = end;
            } else if (current == ':' && TryReadFunction(css, index, ":host", out argument, out end)) {
                result.Append(":where(").Append(host).Append(":is(").Append(argument).Append("))");
                index = end;
            } else if (current == ':' && StartsWithName(css, index, ":host")) {
                result.Append(":where(").Append(host).Append(')');
                index += 5;
            } else {
                result.Append(current);
                index++;
            }
        }
        return result.ToString();
    }

    private static bool TryReadFunction(string css, int start, string name, out string argument, out int end) {
        argument = string.Empty;
        end = start;
        int open = start + name.Length;
        if (open >= css.Length || css[open] != '(' || string.Compare(css, start, name, 0, name.Length, StringComparison.OrdinalIgnoreCase) != 0) return false;
        int depth = 0;
        for (int index = open; index < css.Length; index++) {
            char current = css[index];
            if (current is '"' or '\'') index = EndOfString(css, index) - 1;
            else if (current is '{' or '}') return false;
            else if (current == '(') depth++;
            else if (current == ')' && --depth == 0) {
                argument = css.Substring(open + 1, index - open - 1);
                end = index + 1;
                return argument.Trim().Length > 0;
            }
        }
        return false;
    }

    private static bool StartsWithName(string css, int start, string name) {
        int end = start + name.Length;
        return string.Compare(css, start, name, 0, name.Length, StringComparison.OrdinalIgnoreCase) == 0
            && (end >= css.Length || !(char.IsLetterOrDigit(css[end]) || css[end] is '-' or '_' or '(' or '\\'));
    }

    private static int EndOfString(string css, int start) {
        for (int index = start + 1; index < css.Length; index++) {
            if (css[index] == '\\') index++;
            else if (css[index] == css[start] || css[index] == '\n') return index + 1;
        }
        return css.Length;
    }

    private static int EndOfComment(string css, int start) {
        int end = css.IndexOf("*/", start + 2, StringComparison.Ordinal);
        return end < 0 ? css.Length : end + 2;
    }
}
