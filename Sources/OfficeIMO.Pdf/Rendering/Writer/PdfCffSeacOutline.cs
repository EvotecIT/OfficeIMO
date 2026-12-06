using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Resolves a name-keyed CFF accent into plain Type 2 cubic paths for a CID Font DICT.</summary>
internal sealed class PdfCffSeacOutline : IOfficeCffPathSink, IDisposable {
    private const int MaximumOutlineBytes = ushort.MaxValue - 6; // Reserve space for the optional width and endchar.
    private readonly MemoryStream _outline = new();
    private double _x;
    private double _y;

    internal static byte[] Flatten(OfficeCffFontData font, int glyph, OfficeCffOperationBudget budget) {
        using var path = new PdfCffSeacOutline();
        var interpreter = new OfficeType2CharStringInterpreter(font, glyph, path, default, budget);
        interpreter.RenderForSeacFlattening(font.GetCharString(glyph));
        if (!interpreter.UsedSeac) throw new InvalidDataException("A selected CFF accent program has no composition.");

        // Preserve the original delta against the unchanged Private DICT nominalWidthX.
        // An omitted delta still uses defaultWidthX. Width precedes the first rmoveto, or endchar.
        using var output = new MemoryStream(checked((int)path._outline.Length + 6));
        if (interpreter.WidthDelta is double width) WriteExact(output, width);
        path._outline.Position = 0;
        path._outline.CopyTo(output);
        output.WriteByte(14);
        return output.ToArray();
    }

    public void MoveTo(double x, double y) {
        WritePoint(x, y);
        WriteOperator(21); // rmoveto
    }

    public void LineTo(double x, double y) {
        WritePoint(x, y);
        WriteOperator(5); // rlineto
    }

    public void CurveTo(double control1X, double control1Y, double control2X, double control2Y, double x, double y) {
        WritePoint(control1X, control1Y);
        WritePoint(control2X, control2Y);
        WritePoint(x, y);
        WriteOperator(8); // rrcurveto
    }

    public void CloseContour() { } // Type 2 implicitly closes each contour.
    public void Dispose() => _outline.Dispose();

    private void WritePoint(double x, double y) {
        WriteExact(_outline, x - _x);
        WriteExact(_outline, y - _y);
        _x = x;
        _y = y;
    }

    private void WriteOperator(byte value) {
        _outline.WriteByte(value);
        if (_outline.Length > MaximumOutlineBytes)
            throw new InvalidDataException("A CFF accent exceeds the subset outline budget.");
    }

    private static void WriteExact(Stream output, double value) {
        double fixedPoint = value * 65536D;
        if (!(fixedPoint >= int.MinValue && fixedPoint <= int.MaxValue) || fixedPoint != Math.Truncate(fixedPoint))
            throw new NotSupportedException("A CFF accent coordinate cannot be represented exactly in Type 2.");
        PdfType2CharStringNumber.Write(output, value, int.MaxValue / 65536D);
    }
}
