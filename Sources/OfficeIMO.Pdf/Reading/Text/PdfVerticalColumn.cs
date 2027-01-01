namespace OfficeIMO.Pdf;

/// <summary>The place of a run of vertical writing as a line: the start of its baseline, its direction and its length on the page.</summary>
internal sealed class PdfVerticalColumn {
    private PdfVerticalColumn(double x, double y, double rotationDegrees, double advance) {
        X = x;
        Y = y;
        RotationDegrees = rotationDegrees;
        Advance = advance;
    }

    internal double X { get; }
    internal double Y { get; }
    internal double RotationDegrees { get; }
    internal double Advance { get; }

    /// <summary>Describes a column by the middle of its top and of its bottom.</summary>
    internal static PdfVerticalColumn? Create(double startX, double startY, double endX, double endY, double fontSize) {
        double x = endX - startX, y = endY - startY, length = Math.Sqrt(x * x + y * y);
        if (!(length > 0.000001D) || double.IsInfinity(length)) return null;
        // The baseline of the turned line lies to the left of the middle of the column, looking along the column with its top to the right.
        double offset = fontSize * PdfVerticalText.CenterEm / length;
        return new PdfVerticalColumn(startX + y * offset, startY - x * offset, Math.Atan2(y, x) * 180D / Math.PI, length);
    }
}
