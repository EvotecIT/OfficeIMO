namespace OfficeIMO.Html;

public abstract partial class HtmlRenderVisual {
    // Only CSS relative positioning sets this value. Glyph placement, shadows and
    // transforms also move paint, so Y - LayoutY cannot identify relative paint.
    internal double RelativePaintOffsetY {
        get => _context?.RelativePaintOffsetY ?? 0D;
        private set { if (!RelativePaintOffsetY.Equals(value)) OwnContext().RelativePaintOffsetY = value; }
    }
    // Distance from this visual's bottom edge to the line baseline that its image or other bottom-aligned
    // inline box stands on, so that an inline-block can align with a line that has no text.
    internal double? InlineBaselineInset {
        get => _context?.InlineBaselineInset;
        set { if (InlineBaselineInset != value) OwnContext().InlineBaselineInset = value; }
    }
    internal bool IsOutOfFlowPaint { get; private set; }
    // An automatic vertical inset follows its static source point through
    // columns without contributing to its containing box's normal advance.
    internal bool FollowsColumnStaticPosition { get; private set; }

    internal HtmlRenderVisual TranslateRelativePaint(double offsetX, double offsetY, int paintOrder) {
        HtmlRenderVisual result = TranslatePaint(offsetX, offsetY, paintOrder);
        Mark(result);
        return result;

        void Mark(HtmlRenderVisual visual) {
            if (visual.IsOutOfFlowPaint) return;
            visual.RelativePaintOffsetY += offsetY;
            (visual as HtmlRenderSemanticGroup)?.KeepVisuals();
            if (visual.PaintChildren is { } children) {
                foreach (HtmlRenderVisual child in children) Mark(child);
            }
        }
    }

    // Called only on a freshly translated positioned layer.
    internal HtmlRenderVisual IdentifyOutOfFlowPaint(bool followsColumnStaticPosition = false) {
        FollowsColumnStaticPosition = followsColumnStaticPosition;
        Mark(this);
        return this;

        static void Mark(HtmlRenderVisual visual) {
            visual.IsOutOfFlowPaint = true;
            (visual as HtmlRenderSemanticGroup)?.KeepVisuals();
            if (visual.PaintChildren is { } children) {
                foreach (HtmlRenderVisual child in children) Mark(child);
            }
        }
    }

    internal IReadOnlyList<HtmlRenderVisual>? PaintChildren => this switch {
        HtmlRenderClipGroup clip => clip.Visuals,
        HtmlRenderPathClipGroup path => path.Visuals,
        HtmlRenderEffectGroup effect => effect.Visuals,
        HtmlRenderSemanticGroup semantic => semantic.Visuals,
        HtmlRenderLayoutRegion region => region.Visuals,
        HtmlRenderLogicalTextGroup logical => logical.Visuals,
        HtmlRenderFormField formField => formField.Visuals,
        _ => null
    };

    /// <summary>
    /// <see cref="PaintChildren"/> for queries about translation-invariant state only; a pending
    /// semantic-group translation is not copied, so child positions and paint order may be stale.
    /// </summary>
    internal IReadOnlyList<HtmlRenderVisual>? InvariantPaintChildren =>
        this is HtmlRenderSemanticGroup semantic ? semantic.InvariantVisuals : PaintChildren;

    internal HtmlRenderVisual ProjectPaintChildren(IEnumerable<HtmlRenderVisual> children,
        double offsetX, double offsetY, int paintOrder, bool ownsLogicalText = true) =>
        CopyStackingContextTo(this switch {
            HtmlRenderClipGroup clip => clip.ProjectPaint(children, offsetX, offsetY, paintOrder,
                clip.IsFlowFragment ? RelativePaintOffsetY : 0D),
            HtmlRenderPathClipGroup path => path.ProjectPaint(children, offsetX, offsetY, paintOrder),
            HtmlRenderEffectGroup effect => effect.ProjectPaint(children, offsetX, offsetY, paintOrder),
            HtmlRenderSemanticGroup semantic => semantic.ProjectPaint(children, offsetX, offsetY, paintOrder),
            HtmlRenderLayoutRegion region => region.ProjectPaint(children, offsetX, offsetY, paintOrder),
            HtmlRenderLogicalTextGroup logical => logical.ProjectPaint(children, offsetX, offsetY, paintOrder, ownsLogicalText),
            HtmlRenderFormField formField => formField.ProjectPaint(children, offsetX, offsetY, paintOrder),
            _ => throw new InvalidOperationException("A leaf visual cannot project child paint.")
        });
}
