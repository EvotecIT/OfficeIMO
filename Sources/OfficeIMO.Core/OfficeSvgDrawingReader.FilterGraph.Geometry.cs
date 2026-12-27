namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    // SVG object bounds exclude filter expansion and clipping. Interactive/paint
    // bounds have a different contract; only the leaf geometry helper is shared.
    private static bool TryGetSvgFilterGeometryBounds(IEnumerable<OfficeDrawingElement> elements, out SvgInteractiveBounds bounds, OfficeTransform? into = null) {
        // Bounds are taken in the coordinates of "into", because the box of turned content is not the turned box of the object.
        OfficeTransform target = into ?? OfficeTransform.Identity;
        bounds = default;
        bool found = false;
        foreach (OfficeDrawingElement element in elements) {
            SvgInteractiveBounds current;
            if (element is OfficeDrawingGroup group) {
                if (group.UnfilteredGeometryBounds.HasValue) {
                    var original = group.UnfilteredGeometryBounds.Value;
                    current = new SvgInteractiveBounds(original.Left, original.Top, original.Right, original.Bottom)
                        .Transform(PlaceGroup(group, 0D, 0D));
                } else {
                    if (!TryGetSvgFilterGeometryBounds(group.InnerDrawing.Elements, out current, PlaceGroup(group, group.ContentOffsetX, group.ContentOffsetY))) continue;
                }
            } else if (element is OfficeDrawingEffectGroup effect) {
                if (effect.IsSvgMarkerPaint) continue;
                if (effect.UnfilteredGeometryBounds.HasValue) {
                    var original = effect.UnfilteredGeometryBounds.Value;
                    current = new SvgInteractiveBounds(original.Left, original.Top, original.Right, original.Bottom).Transform(effect.Transform.Then(target));
                } else if (!TryGetSvgFilterGeometryBounds(effect.InnerDrawing.Elements, out current, effect.Transform.Then(target))) continue;
            } else if (element is OfficeDrawingShape shape) {
                current = new SvgInteractiveBounds(0D, 0D, shape.Shape.Width, shape.Shape.Height).Transform(
                    (shape.Shape.Transform ?? OfficeTransform.Identity).Then(OfficeTransform.Translate(shape.X, shape.Y)).Then(target));
            } else if (!TryGetSvgElementBounds(element, out current)) {
                continue;
            } else {
                current = current.Transform(target);
            }
            bounds = found ? bounds.Union(current) : current;
            found = true;
        }
        return found;

        OfficeTransform PlaceGroup(OfficeDrawingGroup group, double offsetX, double offsetY) {
            OfficeTransform placement = OfficeTransform.Translate(group.X + offsetX, group.Y + offsetY);
            if (group.FrameTransform.HasValue) placement = placement.Then(group.FrameTransform.Value.CreateDestinationTransform());
            return placement.Then(target);
        }
    }
}
