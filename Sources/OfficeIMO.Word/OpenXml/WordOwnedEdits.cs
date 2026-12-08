using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>An element of an owned tree, returned by edits so attributes can follow.</summary>
internal readonly struct WordOwnedElement {
    internal WordOwnedElement(OfficeXmlTree tree, int node) {
        Tree = tree;
        Node = node;
    }

    internal OfficeXmlTree Tree { get; }
    internal int Node { get; }

    internal WordOwnedElement SetValue(int namespaceId, string localName, string value) {
        Tree.SetAttribute(Node, namespaceId, localName, value);
        return this;
    }
}

/// <summary>Edits on owned WordprocessingML trees, the low-level counterpart of <see cref="WordXmlEdits"/>.</summary>
internal static class WordOwnedEdits {
    private const int W = OfficeXmlNamespaces.WordprocessingML;

    /// <summary>
    /// Ensures final section properties are present before the first body edit.
    /// </summary>
    internal static void PrepareBodyEdit(WordPackageModel model) {
        if (model.IsDisposedReadCopy) throw new ObjectDisposedException("WordDocument");
        if (model.BodyPrepared) return;
        WordOwnedSave.EnsureBodySectionProperties(model);
        model.BodyPrepared = true;
    }

    /// <summary>
    /// Puts a new, empty element in place of the first child with this name, or inserts one in schema order.
    /// </summary>
    internal static WordOwnedElement ReplaceChild(OfficeXmlTree tree, int parent, string localName, OfficeXmlChildOrder order) {
        int replacement = tree.CreateElement(W, localName);
        int existing = tree.FindChild(parent, W, localName);
        if (existing != OfficeXmlTree.NoNode) {
            tree.InsertBefore(parent, replacement, existing);
            tree.Remove(existing);
        } else {
            tree.InsertOrdered(parent, replacement, order);
        }
        return new WordOwnedElement(tree, replacement);
    }

    /// <summary>Removes the first child with this name.</summary>
    internal static void RemoveChild(OfficeXmlTree tree, int parent, string localName) {
        int existing = tree.FindChild(parent, W, localName);
        if (existing != OfficeXmlTree.NoNode) tree.Remove(existing);
    }
}
