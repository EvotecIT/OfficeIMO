namespace OfficeIMO.Pdf;

/// <summary>A four-corner selection or hit-test region in visual top-left page coordinates.</summary>
/// <remarks>Visual coordinates are numeric physical points (1/72 inch), with a top-left origin after crop, rotation and /UserUnit scaling. Use the page coordinate mapping methods when calling native read/edit APIs.</remarks>
public sealed class PdfSelectionQuad {
    internal PdfSelectionQuad(PdfSelectionPoint topLeft, PdfSelectionPoint topRight, PdfSelectionPoint bottomRight, PdfSelectionPoint bottomLeft) {
        TopLeft = topLeft;
        TopRight = topRight;
        BottomRight = bottomRight;
        BottomLeft = bottomLeft;
        Left = Math.Min(Math.Min(topLeft.X, topRight.X), Math.Min(bottomRight.X, bottomLeft.X));
        Top = Math.Min(Math.Min(topLeft.Y, topRight.Y), Math.Min(bottomRight.Y, bottomLeft.Y));
        Right = Math.Max(Math.Max(topLeft.X, topRight.X), Math.Max(bottomRight.X, bottomLeft.X));
        Bottom = Math.Max(Math.Max(topLeft.Y, topRight.Y), Math.Max(bottomRight.Y, bottomLeft.Y));
    }

    /// <summary>Top-left corner.</summary>
    public PdfSelectionPoint TopLeft { get; }

    /// <summary>Top-right corner.</summary>
    public PdfSelectionPoint TopRight { get; }

    /// <summary>Bottom-right corner.</summary>
    public PdfSelectionPoint BottomRight { get; }

    /// <summary>Bottom-left corner.</summary>
    public PdfSelectionPoint BottomLeft { get; }

    /// <summary>Smallest horizontal coordinate.</summary>
    public double Left { get; }

    /// <summary>Smallest vertical coordinate.</summary>
    public double Top { get; }

    /// <summary>Largest horizontal coordinate.</summary>
    public double Right { get; }

    /// <summary>Largest vertical coordinate.</summary>
    public double Bottom { get; }

    /// <summary>Axis-aligned bounding width.</summary>
    public double Width => Right - Left;

    /// <summary>Axis-aligned bounding height.</summary>
    public double Height => Bottom - Top;

    /// <summary>Returns true when the point lies inside this quad, with optional tolerance in points.</summary>
    public bool Contains(double x, double y, double tolerance = 0D) {
        if (tolerance < 0D || double.IsNaN(tolerance) || double.IsInfinity(tolerance)) {
            throw new ArgumentOutOfRangeException(nameof(tolerance), "Hit-test tolerance must be finite and non-negative.");
        }

        if (x < Left - tolerance || x > Right + tolerance || y < Top - tolerance || y > Bottom + tolerance) {
            return false;
        }

        PdfSelectionPoint[] points = { TopLeft, TopRight, BottomRight, BottomLeft };
        bool? sign = null;
        for (int i = 0; i < points.Length; i++) {
            PdfSelectionPoint a = points[i];
            PdfSelectionPoint b = points[(i + 1) % points.Length];
            double cross = (b.X - a.X) * (y - a.Y) - (b.Y - a.Y) * (x - a.X);
            if (Math.Abs(cross) <= tolerance) {
                continue;
            }

            bool current = cross > 0D;
            if (sign.HasValue && sign.Value != current) {
                return false;
            }

            sign = current;
        }

        return true;
    }

    internal bool Intersects(double left, double top, double right, double bottom) {
        return Right >= left && Left <= right && Bottom >= top && Top <= bottom;
    }

    // PDF producers write both a perimeter order and two pairs of corners. Order around the centroid for containment.
    // The internal containment math also works in native PDF coordinates when points and queries use the same space.
    internal static PdfSelectionQuad? FromUnorderedCorners(PdfSelectionPoint[] corners) {
        double centerX = (corners[0].X + corners[1].X + corners[2].X + corners[3].X) / 4D;
        double centerY = (corners[0].Y + corners[1].Y + corners[2].Y + corners[3].Y) / 4D;
        PdfSelectionPoint[] ordered = corners
            .OrderBy(point => Math.Atan2(point.Y - centerY, point.X - centerX))
            .ToArray();
        double doubledArea = 0D;
        for (int i = 0; i < ordered.Length; i++) {
            PdfSelectionPoint a = ordered[i], b = ordered[(i + 1) % ordered.Length], c = ordered[(i + 2) % ordered.Length];
            // Contains uses convex half-plane tests. A collinear edge is harmless, but an inward turn is not.
            double turn = (b.X - a.X) * (c.Y - b.Y) - (b.Y - a.Y) * (c.X - b.X);
            if (!(turn >= 0D)) return null;
            doubledArea += a.X * b.Y - b.X * a.Y;
        }
        return Math.Abs(doubledArea) > 1e-6D ? new PdfSelectionQuad(ordered[0], ordered[1], ordered[2], ordered[3]) : null;
    }
}
