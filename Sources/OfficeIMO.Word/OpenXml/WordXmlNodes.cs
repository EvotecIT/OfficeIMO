using System.Text;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Reads of <see cref="OfficeXmlNode"/> elements: attributes without namespace declarations, the text of leaf elements,
/// namespace lookup, and attributes in namespaces outside the fixed set.
/// </summary>
internal static class WordXmlNodes {
    /// <summary>
    /// The attributes of an element without its namespace declarations. Markup-compatibility attributes such as
    /// <c>mc:Ignorable</c> are included.
    /// </summary>
    internal static List<WordXmlAttribute> Attributes(OfficeXmlNode element) {
        var attributes = new List<WordXmlAttribute>();
        AddAttributes(element, attributes);
        return attributes;
    }

    internal static void AddAttributes(OfficeXmlNode element, List<WordXmlAttribute> attributes) {
        if (element.IsNone) return;
        if (element.Tree is OfficeXmlTree tree) {
            int node = element.Node;
            int count = tree.AttributeCountOf(node);
            for (int index = 0; index < count; index++) {
                string value = tree.GetAttributeAt(node, index, out OfficeXmlName name);
                if (IsDeclaration(name)) continue;
                attributes.Add(new WordXmlAttribute(name.Prefix ?? string.Empty, name.LocalName, NamespaceUriOf(tree, name), value));
            }
        }
    }

    /// <summary>Whether the element has an attribute that <paramref name="match"/> accepts, read without a list.</summary>
    internal static bool AnyAttribute(OfficeXmlNode element, Func<string, string, string, bool> match) {
        if (element.IsNone) return false;
        if (element.Tree is OfficeXmlTree tree) {
            int node = element.Node;
            int count = tree.AttributeCountOf(node);
            for (int index = 0; index < count; index++) {
                string value = tree.GetAttributeAt(node, index, out OfficeXmlName name);
                if (IsDeclaration(name)) continue;
                if (match(name.LocalName, NamespaceUriOf(tree, name), value)) return true;
            }
            return false;
        }
        foreach (WordXmlAttribute attribute in Attributes(element)) {
            if (match(attribute.LocalName, attribute.NamespaceUri, attribute.Value)) return true;
        }
        return false;
    }

    private static bool IsDeclaration(in OfficeXmlName name) =>
        name.NamespaceId == OfficeXmlNamespaces.Xmlns
        || name.NamespaceId == OfficeXmlNamespaces.None && string.Equals(name.LocalName, "xmlns", StringComparison.Ordinal);

    private static string NamespaceUriOf(OfficeXmlTree tree, in OfficeXmlName name) =>
        name.NamespaceId == OfficeXmlNamespaces.None ? string.Empty : tree.Namespaces.GetUriById(name.UriId);

    /// <summary>The value of an attribute named by namespace URI, for namespaces outside the fixed set.</summary>
    internal static string? Attribute(OfficeXmlNode element, string namespaceUri, string localName) {
        if (element.IsNone) return null;
        if (OfficeXmlNamespaces.TryGetKnownId(namespaceUri, out int id)) return element.Attribute(id, localName);
        if (namespaceUri.Length == 0) return element.Attribute(localName);
        foreach (WordXmlAttribute attribute in Attributes(element)) {
            if (string.Equals(attribute.LocalName, localName, StringComparison.Ordinal)
                && string.Equals(attribute.NamespaceUri, namespaceUri, StringComparison.Ordinal)) {
                return attribute.Value;
            }
        }
        return null;
    }

    /// <summary>Removes an attribute named by namespace URI.</summary>
    internal static void RemoveAttribute(OfficeXmlNode element, string namespaceUri, string localName) {
        if (element.IsNone) return;
        if (element.Tree is OfficeXmlTree tree) {
            tree.RemoveAttribute(element.Node, NamespaceIdOf(tree, namespaceUri), localName);
        }
    }

    /// <summary>Sets an attribute named by namespace URI, keeping its place when it exists.</summary>
    internal static void SetAttribute(OfficeXmlNode element, string prefix, string namespaceUri, string localName, string value) {
        if (element.Tree is OfficeXmlTree tree) {
            tree.SetAttribute(element.Node, NamespaceIdOf(tree, namespaceUri), localName, value);
        }
    }

    private static int NamespaceIdOf(OfficeXmlTree tree, string namespaceUri) {
        if (namespaceUri.Length == 0) return OfficeXmlNamespaces.None;
        return OfficeXmlNamespaces.TryGetKnownId(namespaceUri, out int id) ? id : tree.Namespaces.GetId(namespaceUri);
    }

    /// <summary>
    /// The text of the element: the text of its leaf elements, in document order.
    /// Whitespace between child elements is not text.
    /// </summary>
    internal static string InnerText(OfficeXmlNode element) {
        if (element.IsNone) return string.Empty;
        OfficeXmlNode first = element.FirstChild;
        if (first.IsNone) return element.InnerText;
        if (first.NextSibling.IsNone) {
            OfficeXmlNode grandchild = first.FirstChild;
            if (grandchild.IsNone) return first.InnerText;
        }
        var builder = new StringBuilder();
        AppendInnerText(element, builder);
        return builder.ToString();
    }

    internal static void AppendInnerText(OfficeXmlNode element, StringBuilder builder) {
        OfficeXmlNode child = element.FirstChild;
        if (child.IsNone) {
            builder.Append(element.InnerText);
            return;
        }
        for (; !child.IsNone; child = child.NextSibling) AppendInnerText(child, builder);
    }

    /// <summary>The elements below <paramref name="element"/> in document order.</summary>
    internal static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode element) {
        if (element.IsNone) yield break;
        OfficeXmlNode node = element.FirstChild;
        while (!node.IsNone) {
            yield return node;
            OfficeXmlNode child = node.FirstChild;
            if (!child.IsNone) {
                node = child;
                continue;
            }
            while (!node.IsNone && node != element && node.NextSibling.IsNone) node = node.Parent;
            if (node.IsNone || node == element) yield break;
            node = node.NextSibling;
        }
    }

    /// <summary>The nearest ancestor with this name, the element itself excluded, or none.</summary>
    internal static OfficeXmlNode Ancestor(OfficeXmlNode element, int namespaceId, string localName) =>
        element.IsNone ? default : element.Parent.AncestorOrSelf(namespaceId, localName);

    /// <summary>The first element with this name below <paramref name="element"/>, or none.</summary>
    internal static OfficeXmlNode FirstDescendant(OfficeXmlNode element, int namespaceId, string localName) {
        foreach (OfficeXmlNode node in Descendants(element)) {
            if (node.Is(namespaceId, localName)) return node;
        }
        return default;
    }

    internal static bool HasDescendant(OfficeXmlNode element, int namespaceId, string localName) => !FirstDescendant(element, namespaceId, localName).IsNone;

    /// <summary>
    /// The properties of a run to read. Some programs write several <c>w:rPr</c> elements into one run, which Word reads as one:
    /// each adds to those before it and replaces the settings it repeats. Such a run gives a copy in a
    /// tree of its own, so reading does not add to the document.
    /// </summary>
    internal static OfficeXmlNode ReadRunProperties(OfficeXmlNode run) {
        OfficeXmlNode first = run.WChild("rPr");
        if (first.IsNone || first.NextSiblingNamed(WordXml.W, "rPr").IsNone) return first;
        OfficeXmlTree tree = OfficeXmlTree.Create(first.Tree!.Namespaces, WordXml.W, "rPr");
        var merged = new OfficeXmlNode(tree, tree.ImportElement(first.Tree, first.Node));
        for (OfficeXmlNode next = first; !(next = next.NextSiblingNamed(WordXml.W, "rPr")).IsNone;) MergeRunProperties(merged, next);
        return merged;
    }

    /// <summary>The properties of a run to edit, created as its first child when missing, with further <c>w:rPr</c> elements folded into them.</summary>
    internal static OfficeXmlNode EditRunProperties(OfficeXmlNode run) {
        OfficeXmlNode properties = run.GetOrPrependChild(WordXml.W, "rPr");
        for (OfficeXmlNode next; !(next = properties.NextSiblingNamed(WordXml.W, "rPr")).IsNone; next.Remove())
            MergeRunProperties(properties, next);
        return properties;
    }

    private static void MergeRunProperties(OfficeXmlNode target, OfficeXmlNode source) {
        bool sameTree = ReferenceEquals(source.Tree, target.Tree);
        foreach (OfficeXmlNode property in source.Elements().ToList()) {
            // Inserting into another tree copies the property.
            OfficeXmlNode added = sameTree ? property.Clone() : property;
            OfficeXmlNode earlier = target.Elements().FirstOrDefault(child => child.LocalName == property.LocalName && child.NamespaceUri == property.NamespaceUri);
            if (earlier.IsNone && WRPrView.Order.RankOf(property.NamespaceId, property.LocalName) >= 0) {
                WordXmlEdits.InsertOrderedPreservingExtensions(target, added, WRPrView.Order);
            } else if (earlier.IsNone) {
                target.Append(added);
            } else {
                target.InsertBefore(added, earlier);
                earlier.Remove();
            }
        }
    }

    /// <summary>The root of the element's tree: the part root for an attached element.</summary>
    internal static OfficeXmlNode Root(OfficeXmlNode element) {
        OfficeXmlNode node = element;
        while (!node.Parent.IsNone) node = node.Parent;
        return node;
    }
}
