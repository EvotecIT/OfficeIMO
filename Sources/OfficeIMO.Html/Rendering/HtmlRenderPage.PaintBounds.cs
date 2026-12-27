using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

public sealed partial class HtmlRenderPage {
    /// <summary>Gets a rectangle that contains everything the visuals paint, including strokes, shadows and glyph overhang.</summary>
    internal static (double Left, double Top, double Right, double Bottom) MeasurePaint(IReadOnlyList<HtmlRenderVisual> visuals, CancellationToken cancellationToken) =>
        MeasurePaintCore(visuals, cancellationToken) ?? (0D, 0D, 0D, 0D);

    private static (double Left, double Top, double Right, double Bottom)? MeasurePaintCore(IReadOnlyList<HtmlRenderVisual> visuals, CancellationToken cancellationToken) {
        (double Left, double Top, double Right, double Bottom)? result = null;
        foreach (HtmlRenderVisual visual in visuals) {
            cancellationToken.ThrowIfCancellationRequested();
            (double Left, double Top, double Right, double Bottom)? paint;
            if (HtmlRenderLayoutEngine.GetGroupChildren(visual) is { } children) {
                paint = MeasurePaintCore(children, cancellationToken);
                if (paint is { } inner) paint = visual is HtmlRenderEffectGroup effect
                    ? effect.Transform.TransformRectangleBounds(inner.Left, inner.Top, inner.Right - inner.Left, inner.Bottom - inner.Top)
                    : ClipInk(inner, visual);
            } else {
                double left = 1D, top = 1D, right = 1D, bottom = 1D;
                if (visual is HtmlRenderText text) {
                    double overhang = text.Font.Size * 0.35D + (text.Outline?.Width ?? 0D);
                    left = right = bottom = overhang;
                    top = overhang + text.PaintTopOverflow;
                } else if (visual is HtmlRenderShape { InnerShape: { } shape }) {
                    double stroke = shape.StrokeColor.HasValue || shape.StrokeGradient != null || shape.StrokeRadialGradient != null ? shape.StrokeWidth : 0D;
                    left = top = right = bottom = 1D + stroke + (shape.Glow?.Radius ?? 0D);
                    if (shape.Shadow is { } shadow) {
                        double reach = Math.Max(Math.Abs(shadow.OffsetX), Math.Abs(shadow.OffsetY)) + shadow.BlurRadius * 2D + Math.Max(0D, shadow.SpreadRadius);
                        left += reach; top += reach; right += reach; bottom += reach;
                    }
                }
                paint = (visual.X - left, visual.Y - top, visual.X + visual.Width + right, visual.Y + visual.Height + bottom);
            }
            if (paint is not { } area) continue;
            result = result is not { } total ? area
                : (Math.Min(total.Left, area.Left), Math.Min(total.Top, area.Top), Math.Max(total.Right, area.Right), Math.Max(total.Bottom, area.Bottom));
        }
        return result;
    }
}
