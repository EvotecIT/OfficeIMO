namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // A table border box avoids outside floats even though its cells, rather
    // than the table itself, contain descendant floats.
    private static bool AvoidsActiveFloatsAsBlock(HtmlRenderBoxStyle style) =>
        style.Display == "table" || EstablishesFloatContainingBlock(style);

    private HtmlRenderBoxStyle AvoidActiveFloatsForFormattingContext(
        HtmlRenderBoxStyle style,
        double containingWidth,
        double flowHeight,
        HtmlFloatExclusionHistory? activeFloats,
        double? measuredHeight = null,
        double? minimumOuterWidth = null) {
        if (activeFloats == null || activeFloats.Count == 0
            || !AvoidsActiveFloatsAsBlock(style)) return style;

        double originalTop = flowHeight + style.MarginTop;
        double top = originalTop;
        double requiredWidth = style.ExplicitWidth ?? style.MinWidth ?? 0.01D;
        if (style.MaxWidth.HasValue) requiredWidth = Math.Min(requiredWidth, style.MaxWidth.Value);
        if (style.MinWidth.HasValue) requiredWidth = Math.Max(requiredWidth, style.MinWidth.Value);
        if (!style.BorderBox) requiredWidth += style.HorizontalInsets;
        requiredWidth = Math.Max(requiredWidth, (minimumOuterWidth ?? 0D) - style.MarginLeft - style.MarginRight);
        double extent = measuredHeight ?? (style.ExplicitHeight.HasValue
                ? Math.Max(0.01D, Math.Max(style.ExplicitHeight.Value, style.MinHeight ?? 0D) + style.VerticalInsets)
                : Math.Max(0.01D, (style.MinHeight ?? 0D) + style.VerticalInsets));
        for (int attempt = 0; attempt <= activeFloats.Count; attempt++) {
            double left = double.NegativeInfinity;
            double right = double.PositiveInfinity;
            double nextTop = double.PositiveInfinity;
            bool intersectsFloat = false;
            foreach (HtmlFloatExclusion exclusion in activeFloats.Between(top, top + extent,
                count => ChargeLayoutOperations(count, "active float exclusion history"))) {
                if (exclusion.Width <= 0.01D) continue;
                if (exclusion.Y >= top + extent - 0.0001D || exclusion.Bottom <= top + 0.0001D) continue;
                intersectsFloat = true;
                if (exclusion.Side == "left") left = Math.Max(left, exclusion.Right);
                else if (exclusion.Side == "right") right = Math.Min(right, exclusion.X);
                nextTop = Math.Min(nextTop, exclusion.Bottom);
            }

            // Floats can stand in the margins of the box, which only its border box avoids.
            double marginLeft = Math.Max(style.MarginLeft, left);
            double marginRight = Math.Max(style.MarginRight, containingWidth - right);
            double available = containingWidth - marginLeft - marginRight;
            // An over-wide box still belongs below the float once no float
            // intersects it; it may then overflow the containing width.
            if (!intersectsFloat || available >= requiredWidth - 0.0001D && available > 1D) {
                if (top == originalTop && marginLeft == style.MarginLeft && marginRight == style.MarginRight) return style;
                HtmlRenderBoxStyle adjusted = style.Clone();
                adjusted.MarginTop += top - originalTop;
                adjusted.MarginLeft = marginLeft;
                adjusted.MarginRight = marginRight;
                return adjusted;
            }

            if (double.IsPositiveInfinity(nextTop) || nextTop <= top + 0.0001D) break;
            top = nextTop;
        }
        return style;
    }
}
