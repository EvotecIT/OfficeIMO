namespace OfficeIMO.Html;

public abstract partial class HtmlRenderVisual {
    // Placement copies a visual several times, and copies carry the same layout context.
    // They share one instance until a visual changes its own.
    private LayoutContext? _context;

    // These two differ between the visuals of nearly every box, so they are not worth a context of their own.
    private int? _semanticSourceOrder;

    private void ShareContextOf(HtmlRenderVisual source) {
        _context = source._context;
        _semanticSourceOrder = source._semanticSourceOrder;
        PaintProjectionIdentity = source.PaintProjectionIdentity;
    }

    // A shared instance is never changed, so every change starts from a private copy.
    private LayoutContext OwnContext() => _context = _context?.Copy() ?? new LayoutContext();

    /// <summary>Layout state that places a visual in source, stacking and paint order.</summary>
    private sealed class LayoutContext {
        internal HtmlRenderPaintPhase? AtomicSourcePaintPhase;
        internal double? InlineBaselineInset;
        internal HtmlRenderSourceOrderScope? SourceOrderScope;
        internal HtmlRenderStackingContext? StackingContext;
        internal double RelativePaintOffsetY;
        internal object? BoxPaintOwner;
        internal HtmlRenderBoxDecoration? BoxDecoration;

        internal LayoutContext Copy() => (LayoutContext)MemberwiseClone();
    }
}
