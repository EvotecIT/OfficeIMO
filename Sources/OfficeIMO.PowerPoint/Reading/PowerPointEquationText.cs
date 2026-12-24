using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

/// <summary>
/// Writes an equation (<c>a14:m</c>) of a text paragraph on one line, such as <c>(a)/(b)</c> or <c>x^(2)</c>, in the
/// notation Word equations are exported with.
/// </summary>
internal static class PowerPointEquationText {
    internal const string Namespace = "http://schemas.microsoft.com/office/drawing/2010/main";
    private const int M = OfficeXmlNamespaces.Math;

    internal static bool IsEquation(OfficeXmlNode paragraphChild) =>
        paragraphChild.LocalName == "m" && paragraphChild.NamespaceUri == Namespace;

    internal static string Read(OfficeXmlNode equation) {
        var text = new StringBuilder();
        AppendChildren(text, equation);
        return PlainLetters(text.ToString());
    }

    private static void AppendChildren(StringBuilder text, OfficeXmlNode parent) {
        foreach (OfficeXmlNode child in parent.Children()) {
            if (child.NamespaceId == M) Append(text, child);
        }
    }

    private static void Append(StringBuilder text, OfficeXmlNode node) {
        switch (node.LocalName) {
            case "t":
                text.Append(node.InnerText);
                break;
            case "f":
                string? type = Property(node, "type");
                if (type is "lin" or "skw") {
                    AppendParts(text, node, "", "num", type == "lin" ? "/" : "\u2044", "den", "");
                } else if (type == "noBar") {
                    AppendParts(text, node, "stack(", "num", ",", "den", ")");
                } else {
                    AppendParts(text, node, "(", "num", ")/(", "den", ")");
                }
                break;
            case "sSup":
            case "sSub":
            case "sSubSup":
                AppendChildren(text, node.Child(M, "e"));
                AppendScripts(text, node);
                break;
            case "sPre":
                AppendScripts(text, node);
                AppendChildren(text, node.Child(M, "e"));
                break;
            case "limLow":
            case "limUpp":
                AppendChildren(text, node.Child(M, "e"));
                AppendWrapped(text, node.LocalName == "limLow" ? "_(" : "^(", node.Child(M, "lim"));
                break;
            case "rad":
                int start = text.Length;
                if (!IsOn(node, "degHide")) AppendChildren(text, node.Child(M, "deg"));
                if (text.Length == start) text.Append("sqrt(");
                else text.Insert(start, "root(").Append(',');
                AppendChildren(text, node.Child(M, "e"));
                text.Append(')');
                break;
            case "nary":
                text.Append(Property(node, "chr") switch { null or "\u222b" => "int", "\u2211" => "sum", "\u220f" => "prod", string other => other });
                if (!IsOn(node, "subHide")) AppendWrapped(text, "_(", node.Child(M, "sub"));
                if (!IsOn(node, "supHide")) AppendWrapped(text, "^(", node.Child(M, "sup"));
                AppendWrapped(text, "(", node.Child(M, "e"));
                break;
            case "func":
                AppendChildren(text, node.Child(M, "fName"));
                AppendWrapped(text, "(", node.Child(M, "e"));
                break;
            case "d":
                text.Append(Property(node, "begChr") ?? "(");
                AppendList(text, node, "e", Property(node, "sepChr") ?? "\u2502");
                text.Append(Property(node, "endChr") ?? ")");
                break;
            case "m":
                AppendList(text.Append("matrix("), node, "mr", ";");
                text.Append(')');
                break;
            case "mr":
                AppendList(text, node, "e", ",");
                break;
            case "eqArr":
                AppendList(text.Append("eqarray("), node, "e", ";");
                text.Append(')');
                break;
            case "acc":
                string accent = Property(node, "chr") ?? "\u0302";
                string? name = accent switch {
                    "^" or "\u0302" => "hat", "~" or "\u0303" => "tilde", "." or "\u0307" => "dot", "\u00a8" or "\u0308" => "ddot", _ => null
                };
                AppendChildren(text.Append(name == null ? "accent(" + accent + "," : name + "("), node.Child(M, "e"));
                text.Append(')');
                break;
            case "phant":
                if (Property(node, "show") is null || IsOn(node, "show")) AppendChildren(text, node.Child(M, "e"));
                break;
            case "bar":
                AppendChildren(text.Append("bar("), node.Child(M, "e"));
                text.Append(')');
                break;
            default:
                AppendChildren(text, node);
                break;
        }
    }

    private static void AppendParts(StringBuilder text, OfficeXmlNode node, string before, string first, string between, string second, string after) {
        AppendChildren(text.Append(before), node.Child(M, first));
        AppendChildren(text.Append(between), node.Child(M, second));
        text.Append(after);
    }

    private static void AppendScripts(StringBuilder text, OfficeXmlNode node) {
        AppendWrapped(text, "_(", node.Child(M, "sub"));
        AppendWrapped(text, "^(", node.Child(M, "sup"));
    }

    private static void AppendWrapped(StringBuilder text, string opening, OfficeXmlNode content) {
        int start = text.Length;
        AppendChildren(text, content);
        if (text.Length > start) text.Insert(start, opening).Append(')');
    }

    private static void AppendList(StringBuilder text, OfficeXmlNode node, string itemName, string separator) {
        bool first = true;
        foreach (OfficeXmlNode item in node.Children(M, itemName)) {
            if (!first) text.Append(separator);
            first = false;
            if (itemName == "mr") Append(text, item);
            else AppendChildren(text, item);
        }
    }

    // The value of a property such as m:fPr/m:type; null when the equation leaves it out.
    private static string? Property(OfficeXmlNode node, string name) {
        OfficeXmlNode property = node.Child(M, node.LocalName + "Pr").Child(M, name);
        return property.IsNone ? null : property.Attribute(M, "val") ?? string.Empty;
    }

    // A switch without a value is on; one the equation leaves out is off.
    private static bool IsOn(OfficeXmlNode node, string name) => Property(node, name) is not (null or "0" or "off" or "false");

    // PowerPoint stores the slanted and bold letters of an equation as mathematical characters, which a search for the
    // plain letters does not find.
    private static string PlainLetters(string text) {
        StringBuilder? plain = null;
        for (int index = 0; index < text.Length; index++) {
            bool mathematical = text[index] == '\ud835' && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]);
            if (!mathematical && text[index] != '\u210e') {
                plain?.Append(text[index]);
                continue;
            }
            plain ??= new StringBuilder(text, 0, index, text.Length);
            plain.Append(mathematical ? text.Substring(index++, 2).Normalize(NormalizationForm.FormKC) : "h");
        }
        return plain?.ToString() ?? text;
    }
}
