using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

/// <summary>Resolves DrawingML group coordinates in points for both rendering and source citations.</summary>
internal static class PowerPointGroupGeometry {
    private const int Presentation = OfficeXmlNamespaces.PresentationML;
    private const int Drawing = OfficeXmlNamespaces.DrawingML;

    internal static OfficeXmlNode FindTransform(OfficeXmlNode group) =>
        group.Child(Presentation, "grpSpPr").Child(Drawing, "xfrm");

    internal static bool TryGetOrigin(OfficeXmlNode transform, out double left, out double top) {
        OfficeXmlNode offset = transform.Child(Drawing, "off");
        long? x = offset.Int64Attribute("x");
        long? y = offset.Int64Attribute("y");
        left = PowerPointUnits.ToPoints(x.GetValueOrDefault());
        top = PowerPointUnits.ToPoints(y.GetValueOrDefault());
        return x.HasValue && y.HasValue;
    }

    internal static bool TryGetChildMapping(OfficeXmlNode transform,
        out (double OffsetX, double OffsetY, double Width, double Height, double ScaleX, double ScaleY) mapping) {
        OfficeXmlNode extent = transform.Child(Drawing, "ext");
        OfficeXmlNode childOffset = transform.Child(Drawing, "chOff");
        OfficeXmlNode childExtent = transform.Child(Drawing, "chExt");
        long? width = extent.Int64Attribute("cx");
        long? height = extent.Int64Attribute("cy");
        long? childX = childOffset.Int64Attribute("x");
        long? childY = childOffset.Int64Attribute("y");
        long childWidth = childExtent.Int64Attribute("cx").GetValueOrDefault();
        long childHeight = childExtent.Int64Attribute("cy").GetValueOrDefault();

        mapping = default;
        if (!width.HasValue || !height.HasValue || !childX.HasValue || !childY.HasValue
            || childWidth == 0L || childHeight == 0L) {
            return false;
        }

        double scaleX = width.Value / (double)childWidth;
        double scaleY = height.Value / (double)childHeight;
        mapping = (-PowerPointUnits.ToPoints(childX.Value) * scaleX,
            -PowerPointUnits.ToPoints(childY.Value) * scaleY,
            PowerPointUnits.ToPoints(width.Value), PowerPointUnits.ToPoints(height.Value), scaleX, scaleY);
        return true;
    }

    internal static OfficeImageFrameTransform CreateFrameTransform(OfficeXmlNode transform, double left, double top,
        double width, double height) =>
        new(transform.Int32Attribute("rot") / 60000D ?? 0D, left + width / 2D, top + height / 2D,
            transform.BooleanAttribute("flipH") == true, transform.BooleanAttribute("flipV") == true);

    /// <summary>Returns the bounds of the authored shape after applying the transforms of its enclosing groups.</summary>
    internal static bool TryGetSlideBounds(PowerPointShape shape,
        out (double Left, double Top, double Width, double Height, bool IsAxisAligned) bounds) {
        bounds = default;
        if (!TryGetPlacement(shape, out OfficeTransform placement, out var local, out _, out _)) return false;
        try {
            var rectangle = placement.TransformRectangleBounds(local.Left, local.Top, local.Width, local.Height);
            bool axisAligned = (placement.M12 == 0D && placement.M21 == 0D) || (placement.M11 == 0D && placement.M22 == 0D);
            double placedWidth = rectangle.Right - rectangle.Left;
            double placedHeight = rectangle.Bottom - rectangle.Top;
            if (double.IsNaN(placedWidth) || double.IsInfinity(placedWidth)
                || double.IsNaN(placedHeight) || double.IsInfinity(placedHeight)) return false;
            bounds = (rectangle.Left, rectangle.Top, placedWidth, placedHeight, axisAligned);
            return placedWidth > 0D || placedHeight > 0D;
        } catch (ArgumentOutOfRangeException) {
            return false;
        }
    }

    /// <summary>
    /// Returns the frame, rotation and flips that show the shape on the slide the way its enclosing groups do. A group
    /// scaled differently in each direction can also skew a rotated shape, which a frame cannot express.
    /// </summary>
    internal static bool TryGetSlideFrame(PowerPointShape shape, out (double Left, double Top, double Width, double Height,
        double Rotation, bool HorizontalFlip, bool VerticalFlip) frame) {
        frame = default;
        if (!TryGetPlacement(shape, out OfficeTransform placement, out var local, out bool flipH, out bool flipV)) return false;
        double width = local.Width * Math.Sqrt(placement.M11 * placement.M11 + placement.M12 * placement.M12);
        double height = local.Height * Math.Sqrt(placement.M21 * placement.M21 + placement.M22 * placement.M22);
        OfficePoint center = placement.TransformPoint(new OfficePoint(local.Left + local.Width / 2D, local.Top + local.Height / 2D));
        double direction = flipH ? -1D : 1D;
        double rotation = Math.Round(Math.Atan2(placement.M12 * direction, placement.M11 * direction) * 180D / Math.PI, 4);
        frame = (center.X - width / 2D, center.Y - height / 2D, width, height, rotation < 0D ? rotation + 360D : rotation + 0D, flipH, flipV);
        return !double.IsNaN(width + height) && !double.IsInfinity(width + height);
    }

    // The transform from the shape's own coordinates to the slide, and the flips of the shape and its groups combined.
    private static bool TryGetPlacement(PowerPointShape shape, out OfficeTransform placement,
        out (double Left, double Top, double Width, double Height) local, out bool flipH, out bool flipV) {
        placement = OfficeTransform.Identity;
        local = default;
        flipH = shape.HorizontalFlip == true;
        flipV = shape.VerticalFlip == true;
        if (!shape.TryGetExportBoundsPoints(out double left, out double top, out double width, out double height)
            || width < 0D || height < 0D || (width == 0D && height == 0D)) {
            return false;
        }

        local = (left, top, width, height);
        try {
            placement = new OfficeImageFrameTransform(shape.Rotation ?? 0D, left + width / 2D, top + height / 2D,
                shape.HorizontalFlip == true, shape.VerticalFlip == true).CreateDestinationTransform();
            for (OfficeXmlNode group = shape.XmlElement.Parent; group.Is(Presentation, "grpSp")
                 || group.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility; group = group.Parent) {
                // A shape stored as alternate content is placed by the group around it.
                if (group.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility) continue;
                OfficeXmlNode transform = FindTransform(group);
                if (!TryGetOrigin(transform, out double groupLeft, out double groupTop)
                    || !TryGetChildMapping(transform, out var child)
                    || child.ScaleX <= 0D || child.ScaleY <= 0D || child.Width <= 0D || child.Height <= 0D) {
                    return false;
                }

                placement = placement.Then(OfficeTransform.Scale(child.ScaleX, child.ScaleY))
                    .Then(OfficeTransform.Translate(groupLeft + child.OffsetX, groupTop + child.OffsetY))
                    .Then(CreateFrameTransform(transform, groupLeft, groupTop, child.Width, child.Height).CreateDestinationTransform());
                flipH ^= transform.BooleanAttribute("flipH") == true;
                flipV ^= transform.BooleanAttribute("flipV") == true;
            }
            return true;
        } catch (ArgumentOutOfRangeException) {
            // Severe group scaling can overflow the affine matrix. Leave the region unknown.
            return false;
        }
    }
}
