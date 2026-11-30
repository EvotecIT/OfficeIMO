using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel.PivotXml;

internal partial class Element {
    private static readonly XName AlternateContent = XName.Get("AlternateContent", CompatibilityUri);
    private static readonly XName Choice = XName.Get("Choice", CompatibilityUri);
    private static readonly XName Fallback = XName.Get("Fallback", CompatibilityUri);
    private const string StrictPrefix = "http://purl.oclc.org/ooxml/";

    // Match the SDK's normalization of Strict names, including r:id and declarations used by QName values.
    private static void NormalizeStrictNamespaces(XElement root) {
        if (!root.Name.NamespaceName.StartsWith(StrictPrefix, StringComparison.Ordinal)
            && !root.Attributes().Any(attribute => attribute.IsNamespaceDeclaration && attribute.Value.StartsWith(StrictPrefix, StringComparison.Ordinal))) return;
        foreach (XElement element in root.DescendantsAndSelf()) {
            string? renamed = TransitionalUri(element.Name.NamespaceName);
            if (renamed != null) element.Name = XName.Get(element.Name.LocalName, renamed);
            for (XAttribute? attribute = element.FirstAttribute; attribute != null;) {
                XAttribute? next = attribute.NextAttribute;
                if (attribute.IsNamespaceDeclaration) {
                    string? uri = TransitionalUri(attribute.Value);
                    if (uri != null) attribute.Value = uri;
                } else {
                    string? uri = TransitionalUri(attribute.Name.NamespaceName);
                    if (uri != null) {
                        element.SetAttributeValue(XName.Get(attribute.Name.LocalName, uri), attribute.Value);
                        attribute.Remove();
                    }
                }
                attribute = next;
            }
        }
    }

    private static string? TransitionalUri(string uri) =>
        uri.StartsWith(StrictPrefix, StringComparison.Ordinal) && OfficeXmlNamespaces.TryGetKnownId(uri, out int id)
            ? OfficeXmlNamespaces.KnownUri(id) : null;

    private static Func<string, bool>? CompatibilitySupport(XElement element) =>
        element.AncestorsAndSelf().Last().Annotation<Func<string, bool>>();

    // Project the visible children from the original tree so edits stay inside their wrappers.
    internal static IEnumerable<XElement> ProjectedChildren(XElement parent) =>
        CompatibilitySupport(parent) is { } support ? ProjectChildren(parent, support) : parent.Elements();

    private static IEnumerable<XElement> ProjectChildren(XElement parent, Func<string, bool> support) {
        foreach (XElement child in parent.Elements()) {
            if (child.Name == AlternateContent) {
                if (SelectBranch(child, support) is { } branch) {
                    foreach (XElement projected in ProjectChildren(branch, support)) yield return projected;
                }
            } else if (!IsIgnored(child, support)) {
                yield return child;
            } else if (AppliesCompatibilityRule(child, Compatibility + "ProcessContent", qualified: true)) {
                foreach (XElement projected in ProjectChildren(child, support)) yield return projected;
            }
        }
    }

    private static XElement? ProjectedParent(XElement? element) {
        XElement? parent = element?.Parent;
        while (parent != null) {
            if (parent.Parent is { } wrapper && wrapper.Name == AlternateContent) {
                parent = wrapper.Parent;
            } else if (CompatibilitySupport(parent) is { } support && IsIgnored(parent, support)
                && AppliesCompatibilityRule(parent, Compatibility + "ProcessContent", qualified: true)) {
                parent = parent.Parent;
            } else {
                break;
            }
        }
        return parent;
    }

    private static bool IsProjectedDescendant(XElement element, XElement root, bool excludeExtensions) {
        Func<string, bool>? support = CompatibilitySupport(root);
        if (support != null && IsIgnored(element, support)) return false;
        for (XElement? ancestor = element.Parent; ancestor != null && ancestor != root; ancestor = ancestor.Parent) {
            if (excludeExtensions && ancestor.Name.LocalName == "extLst") return false;
            if (ancestor.Parent is { } wrapper && wrapper.Name == AlternateContent) {
                if (support == null ? excludeExtensions : SelectBranch(wrapper, support) != ancestor) return false;
            }
            if (support != null && IsIgnored(ancestor, support)
                && !AppliesCompatibilityRule(ancestor, Compatibility + "ProcessContent", qualified: true)) return false;
        }
        return true;
    }

    // The record cache replaces rows for every compatibility target, including the inactive branch.
    internal static bool IsProcessContentWrapper(XElement node) =>
        AppliesCompatibilityRule(node, Compatibility + "Ignorable", qualified: false)
        && AppliesCompatibilityRule(node, Compatibility + "ProcessContent", qualified: true);

    private static void ValidateRequiredNamespaces(XElement root, Func<string, bool> support) {
        var pending = new Stack<XElement>();
        pending.Push(root);
        while (pending.Count != 0) {
            XElement node = pending.Pop();
            if ((string?)node.Attribute(Compatibility + "MustUnderstand") is { } required) {
                foreach (string prefix in CompatibilityTokens(required)) {
                    XNamespace? requiredNamespace = node.GetNamespaceOfPrefix(prefix);
                    if (requiredNamespace == null || !IsUnderstood(requiredNamespace.NamespaceName, support)) {
                        throw new XmlException($"Unsupported mc:MustUnderstand namespace prefix '{prefix}' in pivot markup.");
                    }
                }
            }
            if (node.Name == AlternateContent) {
                if (SelectBranch(node, support) is { } selected) pending.Push(selected);
                continue;
            }
            foreach (XElement child in node.Elements()) {
                if (!IsIgnored(child, support) || IsProcessContentWrapper(child)) pending.Push(child);
            }
        }
    }

    private static bool IsIgnored(XElement node, Func<string, bool> support) =>
        !IsUnderstood(node.Name.NamespaceName, support)
        && AppliesCompatibilityRule(node, Compatibility + "Ignorable", qualified: false);

    private static bool AppliesCompatibilityRule(XElement node, XName attribute, bool qualified) {
        foreach (XElement scope in node.AncestorsAndSelf()) {
            if ((string?)scope.Attribute(attribute) is not { } value) continue;
            foreach (string token in CompatibilityTokens(value)) {
                int colon = token.IndexOf(':');
                if (qualified) {
                    if (colon <= 0) continue;
                    string local = token.Substring(colon + 1);
                    if (local != "*" && local != node.Name.LocalName) continue;
                }
                if (scope.GetNamespaceOfPrefix(qualified ? token.Substring(0, colon) : token) == node.Name.Namespace) return true;
            }
        }
        return false;
    }

    private static string[] CompatibilityTokens(string value) =>
        value.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);

    private static bool IsUnderstood(string uri, Func<string, bool> support) =>
        OfficeXmlNamespaces.TryGetKnownId(uri, out int id) && OfficeXmlNamespaces.IsEcma376(id) || support(uri);

    private static XElement? SelectBranch(XElement wrapper, Func<string, bool> supportsNamespace) {
        foreach (XElement branch in wrapper.Elements()) {
            if (branch.Name == Fallback) return branch;
            if (branch.Name != Choice || (string?)branch.Attribute("Requires") is not string requires) continue;
            if (CompatibilityTokens(requires).All(prefix => branch.GetNamespaceOfPrefix(prefix) is { } ns
                && IsUnderstood(ns.NamespaceName, supportsNamespace))) return branch;
        }
        return null;
    }
}
