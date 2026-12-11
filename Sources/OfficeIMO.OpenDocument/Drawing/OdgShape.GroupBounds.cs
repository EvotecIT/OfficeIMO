using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdgShape {
    // Accumulate leaf corners in the target group's coordinate system. Taking
    // an axis-aligned envelope at each level would inflate counter-rotated groups.
    private OdfRect GroupAttachmentBounds() {
        double left = double.PositiveInfinity, top = double.PositiveInfinity;
        double right = double.NegativeInfinity, bottom = double.NegativeInfinity;
        int remaining = 4096;
        Visit(this, OfficeTransform.Identity, 0);
        if (!Finite(right - left) || !Finite(bottom - top))
            throw new InvalidDataException("Group bounds exceed finite coordinates.");
        return new OdfRect(OdfLength.Points(left), OdfLength.Points(top),
            OdfLength.Points(right - left), OdfLength.Points(bottom - top));

        void Visit(OdgShape group, OfficeTransform parent, int depth) {
            if (depth >= 64) throw new NotSupportedException("Group attachment exceeds 64 levels of nesting.");
            bool empty = true;
            foreach (var child in group.Children) {
                if (--remaining < 0) throw new NotSupportedException("Group attachment exceeds 4096 descendants.");
                empty = false;
                var transform = OdfDrawingTransform.Parse(child.Transform).Then(parent);
                if (child.IsGroup) {
                    Visit(child, transform, depth + 1);
                    continue;
                }
                if (child.ElementName == "line") {
                    Include(transform, child.X1.ToPoints(), child.Y1.ToPoints());
                    Include(transform, child.X2.ToPoints(), child.Y2.ToPoints());
                    continue;
                }
                if (child.ElementName is not ("rect" or "ellipse" or "circle" or "frame" or "custom-shape" or "path" or "polygon" or "polyline"))
                    throw new NotSupportedException("Cannot compute group bounds for " + child.ElementName + ". Supply bounded children individually.");
                var box = AttachmentShape(child.Element).AttachmentBounds;
                double x = box.X.ToPoints(), y = box.Y.ToPoints();
                double width = box.Width.ToPoints(), height = box.Height.ToPoints();
                if (width < 0 || height < 0) throw new InvalidDataException("Group child dimensions must be nonnegative.");
                Include(transform, x, y);
                Include(transform, x + width, y);
                Include(transform, x, y + height);
                Include(transform, x + width, y + height);
            }
            if (empty) throw new NotSupportedException("An empty group has no attachment bounds.");
        }

        void Include(OfficeTransform transform, double x, double y) {
            var point = transform.TransformPoint(new OfficePoint(x, y));
            if (!Finite(point.X) || !Finite(point.Y)) throw new InvalidDataException("Group child coordinates must be finite.");
            left = Math.Min(left, point.X);
            top = Math.Min(top, point.Y);
            right = Math.Max(right, point.X);
            bottom = Math.Max(bottom, point.Y);
        }
    }
}
