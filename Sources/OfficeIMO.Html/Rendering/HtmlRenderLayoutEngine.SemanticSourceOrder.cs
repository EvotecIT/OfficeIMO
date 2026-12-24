using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly OfficeIMO.Core.Internal.OfficeSegmentedDictionary<INode, (int Start, int End)> _semanticSourceOrders = new();

    // Text and generated children share the same source coordinate as element
    // containers. Entry/exit positions put ::after beyond every authored child.
    private void InitializeSemanticSourceOrder(INode document) {
        var pending = new Stack<(INode Node, bool Exiting)>();
        pending.Push((document, false));
        int order = 0;
        while (pending.Count > 0) {
            _cancellationToken.ThrowIfCancellationRequested();
            var entry = pending.Pop();
            if (entry.Exiting) {
                var position = _semanticSourceOrders[entry.Node];
                _semanticSourceOrders[entry.Node] = (position.Start, order++);
                continue;
            }
            _semanticSourceOrders[entry.Node] = (order++, 0);
            pending.Push((entry.Node, true));
            // PreviousSibling searches the parent for its own position, so walk the list by index.
            INodeList children = entry.Node.ChildNodes;
            for (int index = children.Length - 1; index >= 0; index--) pending.Push((children[index], false));
        }
    }

    private int? GetSemanticSourceOrder(INode node) =>
        _semanticSourceOrders.TryGetValue(node, out var position) ? position.Start : null;

    private int? GetGeneratedSemanticSourceOrder(IElement element, HtmlPseudoElementKind kind) =>
        _semanticSourceOrders.TryGetValue(element, out var position)
            ? kind == HtmlPseudoElementKind.After ? position.End : position.Start
            : null;

    /// <summary>
    /// Retains a control's source position when its widget is replaced by static
    /// paint. Existing positions of authored descendants remain authoritative.
    /// </summary>
    private void AssignFallbackSourceOrder(IEnumerable<HtmlRenderVisual> visuals, int? sourceOrder) {
        if (!sourceOrder.HasValue) return;
        var pending = new Stack<HtmlRenderVisual>(visuals);
        while (pending.Count > 0) {
            _cancellationToken.ThrowIfCancellationRequested();
            HtmlRenderVisual visual = pending.Pop();
            visual.SemanticSourceOrder ??= sourceOrder;
            IReadOnlyList<HtmlRenderVisual>? children = GetGroupChildren(visual);
            if (children != null) foreach (HtmlRenderVisual child in children) pending.Push(child);
        }
    }
}
