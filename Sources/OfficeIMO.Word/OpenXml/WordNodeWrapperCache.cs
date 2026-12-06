using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>Maintains row and cell wrapper identity while nodes move between trees.</summary>
internal sealed class WordNodeWrapperCache<T> where T : class {
    private readonly Func<T, OfficeXmlNode> _readNode;
    private Dictionary<int, WeakReference<T>>? _ownedWrappers;
    private OfficeXmlTree? _tree;

    internal WordNodeWrapperCache(Func<T, OfficeXmlNode> readNode) => _readNode = readNode;

    internal T? Find(OfficeXmlNode node) {
        Rebind(node.Tree);
        if (node.Tree == null) return null;
        return _ownedWrappers!.TryGetValue(node.Node, out WeakReference<T>? reference) && reference.TryGetTarget(out T? wrapper)
            ? wrapper : null;
    }

    internal void Remember(T wrapper) {
        OfficeXmlNode node = _readNode(wrapper);
        Rebind(node.Tree);
        Store(node, wrapper);
    }

    private void Rebind(OfficeXmlTree? tree) {
        if (ReferenceEquals(_tree, tree)) return;
        Dictionary<int, WeakReference<T>>? previous = _ownedWrappers;
        _tree = tree;
        _ownedWrappers = tree != null ? new Dictionary<int, WeakReference<T>>() : null;
        if (previous == null) return;
        foreach (WeakReference<T> reference in previous.Values) {
            if (reference.TryGetTarget(out T? wrapper)) Store(_readNode(wrapper), wrapper);
        }
    }

    private void Store(OfficeXmlNode node, T wrapper) {
        if (node.Tree == null || !ReferenceEquals(node.Tree, _tree)) return;
        if (!_ownedWrappers!.TryGetValue(node.Node, out WeakReference<T>? previous) || !previous.TryGetTarget(out _))
            _ownedWrappers[node.Node] = new WeakReference<T>(wrapper);
    }
}
