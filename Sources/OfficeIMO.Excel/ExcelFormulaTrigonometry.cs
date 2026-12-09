namespace OfficeIMO.Excel;

/// <summary>
/// Sine and cosine with the argument reduced to [-pi/4, pi/4] here, so results agree across runtimes. The .NET
/// Framework's Math.Sin and Math.Cos reduce with a short pi and lose digits near its multiples, which shows in the
/// tiny real or imaginary parts Excel reports, as in IMSQRT("-4").
/// </summary>
internal static class ExcelFormulaTrigonometry {
    // pi/2 in three parts (Cody and Waite); each product with a quadrant count below 2^20 is exact.
    private const double HalfPi1 = 1.57079632673412561417e+00;
    private const double HalfPi2 = 6.07710050630396597660e-11;
    private const double HalfPi3 = 2.02226624871116645580e-21;
    private const double MaximumReduced = 1e6;

    internal static double Sin(double x) {
        if (!TryReduce(x, out double r, out int quadrant)) return Math.Sin(x);
        return quadrant switch { 0 => Math.Sin(r), 1 => Math.Cos(r), 2 => -Math.Sin(r), _ => -Math.Cos(r) };
    }

    internal static double Cos(double x) {
        if (!TryReduce(x, out double r, out int quadrant)) return Math.Cos(x);
        return quadrant switch { 0 => Math.Cos(r), 1 => -Math.Sin(r), 2 => -Math.Cos(r), _ => Math.Sin(r) };
    }

    private static bool TryReduce(double x, out double reduced, out int quadrant) {
        reduced = x;
        quadrant = 0;
        if (double.IsNaN(x) || Math.Abs(x) > MaximumReduced) return false;
        double k = Math.Round(x / (Math.PI / 2));
        reduced = x - k * HalfPi1 - k * HalfPi2 - k * HalfPi3;
        quadrant = (int)(((long)k % 4 + 4) % 4);
        return true;
    }
}
