using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private sealed record LayoutMovedNode(OfficeXmlNode Element, PowerPointSlide Slide);

    private ConditionalWeakTable<OfficeXmlTree, Dictionary<int, LayoutMovedNode>>? _layoutMovedNodes;

    /// <summary>Records the destination of each element moved from one slide tree to another.</summary>
    internal void RecordLayoutNodeMove(OfficeXmlNode original, OfficeXmlNode destination, PowerPointSlide slide) {
        if (original.Tree is not { } source || destination.Tree == null || ReferenceEquals(source, destination.Tree)) return;
        Dictionary<int, LayoutMovedNode> nodes = (_layoutMovedNodes ??= new()).GetValue(source,
            static _ => new Dictionary<int, LayoutMovedNode>());
        var pending = new Stack<(OfficeXmlNode Source, OfficeXmlNode Destination)>();
        pending.Push((original, destination));
        while (pending.Count > 0) {
            (OfficeXmlNode from, OfficeXmlNode to) = pending.Pop();
            nodes[from.Node] = new LayoutMovedNode(to, slide);
            OfficeXmlNode after = to.FirstChild;
            for (OfficeXmlNode before = from.FirstChild; before.Exists && after.Exists; before = before.NextSibling) {
                pending.Push((before, after));
                after = after.NextSibling;
            }
        }
    }

    /// <summary>Resolves the current address of a node held by a layout wrapper, including repeated moves.</summary>
    internal bool TryResolveLayoutNodeMove(OfficeXmlNode node, out OfficeXmlNode element, out PowerPointSlide? slide) {
        element = node;
        slide = null;
        if (_layoutMovedNodes == null) return false;
        // Each transfer inserts a fresh node, so even a transfer back to an earlier slide advances the chain.
        while (element.Tree is { } tree && _layoutMovedNodes.TryGetValue(tree, out Dictionary<int, LayoutMovedNode>? nodes) &&
            nodes.TryGetValue(element.Node, out LayoutMovedNode? moved)) {
            element = moved.Element;
            slide = moved.Slide;
        }
        return slide != null;
    }
}
