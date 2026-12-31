namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private int _suppressedPageBoundaryDepth;
    // The column content depth inside a spanning block, where a column break has no column to end.
    private int _columnSpannerDepth;

    /// <summary>Ends sibling margin collapse only where the enclosing flow retains page controls.</summary>
    private bool StartsPageMarginGroup(HtmlRenderFlowBlock? previous, HtmlRenderFlowBlock following) {
        if (_suppressedPageBoundaryDepth > 0) return false;
        if (_columnContentDepth > 0)
            return _columnContentDepth != _columnSpannerDepth && previous != null && (BreaksColumn(following.BreakBefore)
                || BreaksColumn(previous.BreakAfter)
                || following.ForcedBreaks.Any(item => item.Edge == HtmlRenderBreakEdge.Leading && BreaksColumn(item.Target))
                || previous.ForcedBreaks.Any(item => item.Edge == HtmlRenderBreakEdge.Trailing && BreaksColumn(item.Target)));
        if (_options.Mode != HtmlRenderMode.Paged) return false;
        if (IsForcedPageBreak(ResolveRootBreakBefore(following))) return true;
        if (previous == null) return false;
        return IsForcedPageBreak(ResolveRootBreakAfter(previous))
            || !string.Equals(previous.PageName, following.PageName, StringComparison.Ordinal);
    }

    private bool BreaksColumn(HtmlPageBreakTarget target) =>
        target == HtmlPageBreakTarget.Column || _options.Mode == HtmlRenderMode.Paged && IsForcedPageBreak(target);

    /// <summary>Preserves source-flow margins beneath owners that omit descendant page boundaries.</summary>
    private readonly struct DescendantPageBoundaryScope : IDisposable {
        private readonly HtmlRenderLayoutEngine _engine;
        private readonly bool _suppressed;
        private readonly bool _isUndivided;

        internal DescendantPageBoundaryScope(HtmlRenderLayoutEngine engine, bool retainsPageBoundaries, bool isUndivided = false) {
            _engine = engine;
            _suppressed = !retainsPageBoundaries;
            _isUndivided = isUndivided;
            if (_suppressed) engine._suppressedPageBoundaryDepth++;
            if (isUndivided) engine._undividedLayoutDepth++;
        }

        public void Dispose() {
            if (_suppressed) _engine._suppressedPageBoundaryDepth--;
            if (_isUndivided) _engine._undividedLayoutDepth--;
        }
    }
}
