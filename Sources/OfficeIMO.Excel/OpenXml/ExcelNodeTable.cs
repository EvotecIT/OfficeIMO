using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.OpenXml;

/// <summary>
/// State attached to elements of owned XML trees. A node keeps its index for the life of its tree, so the tree and
/// index identify it; the table holds the tree weakly and releases its entries with it.
/// </summary>
internal sealed class ExcelNodeTable<T> where T : class {
    private readonly ConditionalWeakTable<OfficeXmlTree, Dictionary<int, T>> _trees = new();

    internal bool TryGetValue(OfficeXmlNode node, out T? value) {
        value = null;
        return node.Tree is { } tree && _trees.TryGetValue(tree, out Dictionary<int, T>? values) && values.TryGetValue(node.Node, out value);
    }

    internal void Set(OfficeXmlNode node, T value) {
        if (node.Tree is not { } tree) return;
        _trees.GetOrCreateValue(tree)[node.Node] = value;
    }

    internal void Remove(OfficeXmlNode node) {
        if (node.Tree is { } tree && _trees.TryGetValue(tree, out Dictionary<int, T>? values)) values.Remove(node.Node);
    }

    internal bool Contains(OfficeXmlNode node) => TryGetValue(node, out _);
}
