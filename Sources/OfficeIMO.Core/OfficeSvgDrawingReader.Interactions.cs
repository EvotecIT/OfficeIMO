using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static void TryAddSvgLink(XElement element, OfficeDrawing linkedContent, OfficeDrawing target, ref int unsupported) {
        XAttribute[] hrefAttributes = element.Attributes()
            .Where(attribute => attribute.Name.LocalName.Equals("href", StringComparison.Ordinal))
            .ToArray();
        if (hrefAttributes.Length == 0) return;
        if (hrefAttributes.Length != 1 ||
            !OfficeDrawingLinkPolicy.TryNormalize(hrefAttributes[0].Value, out string safeUri)) {
            // A relative address leads nowhere once the picture is inside a document. Its content is drawn all the same.
            if (hrefAttributes.Length != 1 || hrefAttributes[0].Value.IndexOf(':') >= 0) unsupported++;
            return;
        }
        if (!TryGetSvgDrawingBounds(linkedContent.Elements, out SvgInteractiveBounds bounds)) return;
        double left = Math.Max(0D, bounds.Left);
        double top = Math.Max(0D, bounds.Top);
        double right = Math.Min(target.Width, bounds.Right);
        double bottom = Math.Min(target.Height, bounds.Bottom);
        if (right <= left || bottom <= top) return;
        string? alternativeText = element.Attributes()
            .FirstOrDefault(attribute => attribute.Name.LocalName.Equals("aria-label", StringComparison.OrdinalIgnoreCase))?.Value;
        if (string.IsNullOrWhiteSpace(alternativeText)) {
            alternativeText = element.Elements()
                .FirstOrDefault(child => child.Name.LocalName.Equals("title", StringComparison.OrdinalIgnoreCase))?.Value;
        }
        target.AddHyperlink(safeUri, left, top, right - left, bottom - top, alternativeText);
    }

    private static bool TryGetSvgDrawingBounds(IEnumerable<OfficeDrawingElement> elements, out SvgInteractiveBounds bounds) {
        bounds = default;
        bool hasBounds = false;
        foreach (OfficeDrawingElement element in elements) {
            if (!TryGetSvgElementBounds(element, out SvgInteractiveBounds current)) continue;
            bounds = hasBounds ? bounds.Union(current) : current;
            hasBounds = true;
        }
        return hasBounds;
    }

    private static bool TryGetSvgElementBounds(OfficeDrawingElement element, out SvgInteractiveBounds bounds) {
        if (element is OfficeDrawingShape drawingShape) {
            // The transform of a shape works on its own coordinates, before the shape is placed.
            bounds = new SvgInteractiveBounds(0D, 0D, drawingShape.Shape.Width, drawingShape.Shape.Height)
                .Transform((drawingShape.Shape.Transform ?? OfficeTransform.Identity).Then(OfficeTransform.Translate(drawingShape.X, drawingShape.Y)));
            return true;
        }
        if (element is OfficeDrawingText text) {
            (double left, double top, double right, double bottom) = OfficeGeometry.GetRotatedRectangleBounds(
                text.X, text.Y, text.Width, text.Height, text.RotationDegrees, text.RotationCenterX, text.RotationCenterY);
            bounds = new SvgInteractiveBounds(left, top, right, bottom);
            return true;
        }
        if (element is OfficeDrawingRichText richText) {
            (double left, double top, double right, double bottom) = OfficeGeometry.GetRotatedRectangleBounds(
                richText.X, richText.Y, richText.Width, richText.Height, richText.RotationDegrees,
                richText.RotationCenterX, richText.RotationCenterY);
            bounds = new SvgInteractiveBounds(left, top, right, bottom);
            return true;
        }
        if (element is OfficeDrawingImage image) {
            (double left, double top, double right, double bottom) = image.Projection.GetDestinationBounds();
            bounds = new SvgInteractiveBounds(left, top, right, bottom);
            return true;
        }
        if (element is OfficeDrawingImagePattern imagePattern) {
            OfficeImagePlacement area = imagePattern.Layout.Area;
            bounds = new SvgInteractiveBounds(area.X, area.Y, area.X + area.Width, area.Y + area.Height);
            return true;
        }
        if (element is OfficeDrawingTilingPattern pattern) {
            OfficeImagePlacement area = pattern.Area;
            bounds = new SvgInteractiveBounds(area.X, area.Y, area.X + area.Width, area.Y + area.Height);
            return true;
        }
        if (element is OfficeDrawingGroup group) {
            bounds = new SvgInteractiveBounds(group.X, group.Y,
                group.X + group.ClipPath.Width, group.Y + group.ClipPath.Height);
            if (group.FrameTransform.HasValue && group.FrameTransform.Value.HasTransform) {
                bounds = bounds.Transform(group.FrameTransform.Value.CreateDestinationTransform());
            }
            return true;
        }
        if (element is OfficeDrawingEffectGroup effectGroup
            && TryGetSvgDrawingBounds(effectGroup.InnerDrawing.Elements, out SvgInteractiveBounds effectBounds)) {
            bounds = effectBounds.Transform(effectGroup.Transform);
            return true;
        }
        bounds = default;
        return false;
    }

    private readonly struct SvgInteractiveBounds {
        internal SvgInteractiveBounds(double left, double top, double right, double bottom) {
            Left = left;
            Top = top;
            Right = right;
            Bottom = bottom;
        }
        internal double Left { get; }
        internal double Top { get; }
        internal double Right { get; }
        internal double Bottom { get; }
        internal SvgInteractiveBounds Union(SvgInteractiveBounds other) => new SvgInteractiveBounds(
            Math.Min(Left, other.Left), Math.Min(Top, other.Top), Math.Max(Right, other.Right), Math.Max(Bottom, other.Bottom));
        internal SvgInteractiveBounds Transform(OfficeTransform transform) {
            (double left, double top, double right, double bottom) = transform.TransformRectangleBounds(
                Left, Top, Right - Left, Bottom - Top);
            return new SvgInteractiveBounds(left, top, right, bottom);
        }
    }
}
