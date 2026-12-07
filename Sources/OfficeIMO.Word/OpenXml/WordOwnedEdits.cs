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

    /// <summary>
    /// Reads an on/off property: missing is off, present with no value or with a true value is on. Returns false for
    /// a value that isn't a valid on/off token, so the caller can handle that case.
    /// </summary>
    internal static bool TryReadOnOff(OfficeXmlTree tree, int element, out bool value) {
        value = false;
        if (element == OfficeXmlTree.NoNode) return true;
        if (!tree.HasAttribute(element, W, "val")) {
            value = true;
            return true;
        }
        // The usual spellings are compared as written, without decoding the value.
        if (tree.AttributeEquals(element, W, "val", "true") || tree.AttributeEquals(element, W, "val", "1")) {
            value = true;
            return true;
        }
        if (tree.AttributeEquals(element, W, "val", "false") || tree.AttributeEquals(element, W, "val", "0")) return true;
        if (OfficeXmlViewValues.ParseOnOff(tree.GetAttribute(element, W, "val")) is not bool parsed) return false;
        value = parsed;
        return true;
    }
}
