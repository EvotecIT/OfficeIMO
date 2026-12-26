using System.Text;
using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Marks on composed shadow content that keep page styles out of a shadow tree and its own styles inside it.
/// </summary>
internal static class HtmlShadowScope {
    /// <summary>The shadow tree an element or a style element belongs to.</summary>
    internal const string TreeAttribute = "data-officeimo-shadow-tree";
    internal const string HostAttribute = "data-officeimo-shadow-host";
    private const string SlottedAttribute = "data-officeimo-shadow-slotted";
    private const string SlotAttribute = "data-officeimo-shadow-slot";

    internal static void MarkHost(IElement host, string scope) => host.SetAttribute(HostAttribute, scope);

    internal static void MarkSlotted(IElement element, string scope, string slot) {
        AddToken(element, SlottedAttribute, scope);
        if (!slot.Any(char.IsWhiteSpace)) AddToken(element, SlotAttribute, scope + ":" + slot);

        static void AddToken(IElement target, string attribute, string token) =>
            target.SetAttribute(attribute, target.GetAttribute(attribute) is { Length: > 0 } existing ? existing + " " + token : token);
    }

    /// <summary>Restricts slotted nodes to the slot that <c>slot[name=x]</c> or <c>slot:not([name])</c> names before the function.</summary>
    private static string SlotRestriction(string slot, string scope) {
        string? name = null;
        int start = slot.IndexOf("[name=", StringComparison.OrdinalIgnoreCase), end = start < 0 ? -1 : slot.IndexOf(']', start);
        if (end > 0) name = slot.Substring(start + 6, end - start - 6).Trim('"', '\'');
        else if (slot.IndexOf(":not([name])", StringComparison.OrdinalIgnoreCase) >= 0) name = string.Empty;
        return name == null || name.IndexOfAny(new[] { '"', '\\' }) >= 0 ? string.Empty : "[" + SlotAttribute + "~=\"" + scope + ":" + name + "\"]";
    }

    /// <summary>
    /// Finds the parent an element has in its own tree. A shadow tree ends at its host, and composed content of other
    /// trees between an element and its parent does not count.
    /// </summary>
    internal static IElement? FindParentInTree(IElement element) {
        string? tree = element.GetAttribute(TreeAttribute);
        for (IElement? parent = element.ParentElement; parent != null; parent = parent.ParentElement) {
            if (tree != null && parent.GetAttribute(HostAttribute) == tree) return null;
            if (parent.GetAttribute(TreeAttribute) == tree) return parent;
        }
        return null;
    }

    /// <summary>Whether a selector mentions the host or slotted nodes, wherever it does.</summary>
    internal static bool MentionsHostOrSlotted(string selector) =>
        selector.IndexOf(HostAttribute, StringComparison.Ordinal) >= 0 || selector.IndexOf(SlottedAttribute, StringComparison.Ordinal) >= 0;

    /// <summary>Whether a compound selector starts with the mark of a host or of slotted nodes.</summary>
    internal static bool StartsWithMark(string compound) =>
        compound.StartsWith("[" + HostAttribute, StringComparison.Ordinal) || compound.StartsWith("[" + SlottedAttribute, StringComparison.Ordinal);

    /// <summary>
    /// Rewrites the shadow selectors of a stylesheet to the marks. A mark comes first in its compound, so that
    /// <see cref="StartsWithMark"/> recognizes it. Rewriting the result again changes nothing.
    /// </summary>
    internal static string RewriteSelectors(string css, string scope) {
        var result = new StringBuilder(css.Length + 64);
        int start = 0, depth = 0;
        for (int index = 0; index < css.Length;) {
            char current = css[index];
            if (current == '\\') index += 2;
            else if (current is '"' or '\'') index = EndOfString(css, index);
            else if (current == '/' && index + 1 < css.Length && css[index + 1] == '*') index = EndOfComment(css, index);
            else if (current == '(' && index >= 3 && string.Compare(css, index - 3, "url", 0, 3, StringComparison.OrdinalIgnoreCase) == 0) index = EndOfUrl(css, index);
            else {
                index++;
                if (current is '(' or '[') depth++;
                else if (current is ')' or ']') depth = Math.Max(0, depth - 1);
                else if (depth == 0 && current is ('{' or '}' or ';')) {
                    // Only what stands before a block is a selector. Declarations keep their values.
                    string text = css.Substring(start, index - start - 1);
                    result.Append(current == '{' ? RewritePrelude(text, scope) : text).Append(current);
                    start = index;
                }
            }
        }
        return result.Append(css, start, css.Length - start).ToString();
    }

    private static string RewritePrelude(string prelude, string scope) {
        if (prelude.IndexOf(':') < 0) return prelude;
        string rewritten = RewriteMarks(prelude, scope);
        if (!MentionsHostOrSlotted(rewritten) || rewritten.TrimStart().StartsWith("@", StringComparison.Ordinal)) return rewritten;
        // The host is outside the tree, so a list that names it beside elements of the tree needs a selector for each side.
        var selectors = new List<string>(HtmlComputedStyleEngine.SplitSelectorList(rewritten));
        var known = new HashSet<string>(selectors, StringComparer.Ordinal);
        int count = selectors.Count;
        for (int index = 0; index < count; index++) {
            if (HtmlComputedStyleEngine.KeepHostAlternatives(selectors[index]) is { } host && known.Add(host)) selectors.Add(host);
        }
        return selectors.Count == count ? rewritten : string.Join(",", selectors);
    }

    private static string RewriteMarks(string css, string scope) {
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
                // Slots are replaced by their nodes, which remember the name of their slot.
                int length = result.Length;
                while (length > 0 && !char.IsWhiteSpace(result[length - 1]) && ",{}>+~;/".IndexOf(result[length - 1]) < 0) length--;
                string restriction = SlotRestriction(result.ToString(length, result.Length - length), scope);
                result.Length = length;
                result.Append(":is(").Append(slotted).Append(restriction).Append(":is(").Append(argument).Append("))");
                index = end;
            } else if (current == ':' && TryReadFunction(css, index, ":host-context", out argument, out end)) {
                result.Append(":is(").Append(host).Append(":is(").Append(argument).Append("),:is(").Append(argument).Append(") ").Append(host).Append(')');
                index = end;
            } else if (current == ':' && TryReadFunction(css, index, ":host", out argument, out end)) {
                result.Append(":is(").Append(host).Append(":is(").Append(argument).Append("))");
                index = end;
            } else if (current == ':' && StartsWithName(css, index, ":host")) {
                result.Append(":is(").Append(host).Append(')');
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
        // Selectors are short. The limit keeps many unclosed functions from scanning the stylesheet again and again.
        int limit = Math.Min(css.Length, open + 2048);
        for (int index = open; index < limit; index++) {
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

    private static int EndOfUrl(string css, int open) {
        int index = open + 1;
        while (index < css.Length && char.IsWhiteSpace(css[index])) index++;
        if (index < css.Length && css[index] is ('"' or '\'')) index = EndOfString(css, index);
        for (; index < css.Length; index++) {
            if (css[index] == '\\') index++;
            else if (css[index] == ')') return index + 1;
        }
        return css.Length;
    }

    private static int EndOfComment(string css, int start) {
        int end = css.IndexOf("*/", start + 2, StringComparison.Ordinal);
        return end < 0 ? css.Length : end + 2;
    }
}
