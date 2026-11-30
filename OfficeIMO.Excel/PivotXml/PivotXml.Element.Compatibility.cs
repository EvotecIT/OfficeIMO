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

    // Project the selected children from the original tree so edits stay inside their choice or fallback.
    internal static IEnumerable<XElement> ProjectedChildren(XElement parent) {
        foreach (XElement element in parent.Elements()) {
            if (element.Name != AlternateContent || CompatibilitySupport(parent) is not { } supportsNamespace) {
                yield return element;
                continue;
            }

            if (SelectBranch(element, supportsNamespace) is { } branch) {
                foreach (XElement child in ProjectedChildren(branch)) yield return child;
            }
        }
    }

    private static XElement? ProjectedParent(XElement? element) {
        XElement? parent = element?.Parent;
        while (parent?.Parent is { } wrapper && wrapper.Name == AlternateContent) parent = wrapper.Parent;
        return parent;
    }

    private static bool IsProjectedDescendant(XElement element, XElement root, bool excludeExtensions) {
        for (XElement? ancestor = element.Parent; ancestor != null && ancestor != root; ancestor = ancestor.Parent) {
            if (excludeExtensions && ancestor.Name.LocalName == "extLst") return false;
            if (ancestor.Parent is { } wrapper && wrapper.Name == AlternateContent) {
                var supportsNamespace = CompatibilitySupport(root);
                if (supportsNamespace == null ? excludeExtensions : SelectBranch(wrapper, supportsNamespace) != ancestor) return false;
            }
        }
        return true;
    }

    private static XElement? SelectBranch(XElement wrapper, Func<string, bool> supportsNamespace) {
        foreach (XElement branch in wrapper.Elements()) {
            if (branch.Name == Fallback) return branch;
            if (branch.Name != Choice || (string?)branch.Attribute("Requires") is not string requires) continue;
            string[] prefixes = requires.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (prefixes.All(prefix => branch.GetNamespaceOfPrefix(prefix) is { } ns
                && (OfficeXmlNamespaces.TryGetKnownId(ns.NamespaceName, out int id) && OfficeXmlNamespaces.IsEcma376(id)
                    || supportsNamespace(ns.NamespaceName)))) return branch;
        }
        return null;
    }
}
