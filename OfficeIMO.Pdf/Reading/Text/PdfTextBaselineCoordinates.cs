namespace OfficeIMO.Pdf;

/// <summary>Projects page-space span origins along and across a painted text baseline without changing source geometry.</summary>
internal readonly struct PdfTextBaselineCoordinates {
    private readonly double _cos;
    private readonly double _sin;
    private readonly bool _useLogicalLayoutBaseline;

    internal PdfTextBaselineCoordinates(double rotationDegrees, bool useLogicalLayoutBaseline = false) {
        double radians = rotationDegrees * Math.PI / 180D;
        // At a quarter turn the zero term comes out near 1e-16, which would split baselines that coincide exactly.
        _cos = SnapZero(Math.Cos(radians));
        _sin = SnapZero(Math.Sin(radians));
        _useLogicalLayoutBaseline = useLogicalLayoutBaseline;
    }

    internal double Along(PdfTextSpan span) => _useLogicalLayoutBaseline
        ? Along(span.LogicalLayoutX, span.LogicalLayoutY) : Along(span.X, span.Y);
    internal double Normal(PdfTextSpan span) => _useLogicalLayoutBaseline
        ? -_sin * span.LogicalLayoutX + _cos * span.LogicalLayoutY : -_sin * span.X + _cos * span.Y;
    internal double Along(double x, double y) => _cos * x + _sin * y;

    private static double SnapZero(double value) => Math.Abs(value) < 1E-12 ? 0D : value;
}
