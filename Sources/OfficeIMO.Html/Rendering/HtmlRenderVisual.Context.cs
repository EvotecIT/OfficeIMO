namespace OfficeIMO.Html;

public abstract partial class HtmlRenderVisual {
    // Placement copies a visual several times, and copies carry the same layout context.
    // They share one instance until a visual changes its own.
    private LayoutContext? _context;

    private void ShareContextOf(HtmlRenderVisual source) => _context = source._context;

    // A shared instance is never changed, so every change starts from a private copy.
    private LayoutContext OwnContext() => _context = _context?.Copy() ?? new LayoutContext();

    /// <summary>Layout state that places a visual in source, stacking and paint order.</summary>
    private sealed class LayoutContext {
        internal int? SemanticSourceOrder;
        internal HtmlRenderPaintPhase? AtomicSourcePaintPhase;
        internal double? InlineBaselineInset;
        internal HtmlRenderSourceOrderScope? SourceOrderScope;
        internal HtmlRenderStackingContext? StackingContext;
        internal object? PaintProjectionIdentity;
        internal double RelativePaintOffsetY;
        internal object? BoxPaintOwner;

        internal LayoutContext Copy() => (LayoutContext)MemberwiseClone();
    }
}
