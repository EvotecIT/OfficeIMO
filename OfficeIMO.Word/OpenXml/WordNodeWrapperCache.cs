using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>Maintains row and cell wrapper identity while nodes move or their package changes representation.</summary>
internal sealed class WordNodeWrapperCache<T> where T : class {
    private readonly Func<T, OfficeXmlNode> _readNode;
    private readonly ConditionalWeakTable<object, StrongBox<T>> _sdkWrappers = new();
    private Dictionary<int, WeakReference<T>>? _ownedWrappers;
    private OfficeXmlTree? _tree;

    internal WordNodeWrapperCache(Func<T, OfficeXmlNode> readNode) => _readNode = readNode;

    internal T? Find(OfficeXmlNode node) {
        Rebind(node.Tree);
        if (node.Tree != null) {
            return _ownedWrappers!.TryGetValue(node.Node, out WeakReference<T>? reference) && reference.TryGetTarget(out T? wrapper)
                ? wrapper : null;
        }
        return node.SdkElement is { } element && _sdkWrappers.TryGetValue(element, out StrongBox<T>? existing)
            ? existing.Value : null;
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
        if (node.Tree != null && ReferenceEquals(node.Tree, _tree)) {
            if (!_ownedWrappers!.TryGetValue(node.Node, out WeakReference<T>? previous) || !previous.TryGetTarget(out _))
                _ownedWrappers[node.Node] = new WeakReference<T>(wrapper);
        } else if (node.SdkElement is { } element && !_sdkWrappers.TryGetValue(element, out _)) {
            _sdkWrappers.Add(element, new StrongBox<T>(wrapper));
        }
    }
}
