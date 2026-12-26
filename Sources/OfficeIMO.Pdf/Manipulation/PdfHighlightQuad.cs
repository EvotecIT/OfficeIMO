using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal readonly struct PdfHighlightQuad {
    public PdfHighlightQuad(double x1, double y1, double x2, double y2, double x3, double y3, double x4, double y4) {
        X1 = x1;
        Y1 = y1;
        X2 = x2;
        Y2 = y2;
        X3 = x3;
        Y3 = y3;
        X4 = x4;
        Y4 = y4;
    }

    public double X1 { get; }
    public double Y1 { get; }
    public double X2 { get; }
    public double Y2 { get; }
    public double X3 { get; }
    public double Y3 { get; }
    public double X4 { get; }
    public double Y4 { get; }

    /// <summary>Whether the sides run along the page axes, so the bounding rectangle says it all.</summary>
    public bool IsUpright {
        get {
            const double tolerance = 1E-6D;
            return Math.Abs(Y1 - Y2) <= tolerance && Math.Abs(X1 - X3) <= tolerance ||
                Math.Abs(X1 - X2) <= tolerance && Math.Abs(Y1 - Y3) <= tolerance;
        }
    }

    public (double X1, double Y1, double X2, double Y2) GetBounds() => (
        Math.Min(Math.Min(X1, X2), Math.Min(X3, X4)), Math.Min(Math.Min(Y1, Y2), Math.Min(Y3, Y4)),
        Math.Max(Math.Max(X1, X2), Math.Max(X3, X4)), Math.Max(Math.Max(Y1, Y2), Math.Max(Y3, Y4)));

    public bool HasBounds(double x1, double y1, double x2, double y2) => GetBounds() == (x1, y1, x2, y2);

    public PdfHighlightQuad Transform(OfficeTransform transform) {
        OfficePoint first = transform.TransformPoint(new OfficePoint(X1, Y1)), second = transform.TransformPoint(new OfficePoint(X2, Y2));
        OfficePoint third = transform.TransformPoint(new OfficePoint(X3, Y3)), fourth = transform.TransformPoint(new OfficePoint(X4, Y4));
        return new PdfHighlightQuad(first.X, first.Y, second.X, second.Y, third.X, third.Y, fourth.X, fourth.Y);
    }
}
