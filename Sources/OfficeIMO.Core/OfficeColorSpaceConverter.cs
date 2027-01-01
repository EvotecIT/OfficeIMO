namespace OfficeIMO.Drawing;

/// <summary>Dependency-free conversion from common device and calibrated color spaces to sRGB.</summary>
public static class OfficeColorSpaceConverter {
    private const double D65X = 0.95047D;
    private const double D65Y = 1D;
    private const double D65Z = 1.08883D;

    // sRGB appearance of the 16 SWOP process solids and overprints, indexed by C*8 + M*4 + Y*2 + K. These are the
    // published process-colour swatch values; interpolating between them approximates a press profile without ICC data.
    private static readonly double[] ProcessSolids = {
        255, 255, 255,  35, 31, 32,  255, 242, 0,  28, 26, 0,
        236, 0, 140,  36, 0, 0,  237, 28, 36,  34, 0, 0,
        0, 173, 239,  0, 15, 36,  0, 166, 80,  0, 19, 0,
        46, 49, 146,  0, 0, 2,  54, 54, 57,  0, 0, 0
    };
    private static readonly double[] ProcessTerms = CreateProcessTerms();

    /// <summary>Converts normalized subtractive device components to sRGB.</summary>
    /// <remarks>
    /// DeviceCMYK has no colorimetric definition. The conversion interpolates multilinearly between the sRGB
    /// appearances of the sixteen SWOP process solids and overprints, so primaries and rich blacks keep their press
    /// appearance (100% K is a soft black, not RGB 0) instead of the darker, oversaturated naive complement.
    /// </remarks>
    public static OfficeColor FromCmyk(double cyan, double magenta, double yellow, double black) {
        CmykToRgb(Clamp01(cyan), Clamp01(magenta), Clamp01(yellow), Clamp01(black), out double red, out double green, out double blue);
        return OfficeColor.FromRgb(ToByte(red / 255D), ToByte(green / 255D), ToByte(blue / 255D));
    }

    /// <summary>Converts 8-bit DeviceCMYK samples with <see cref="FromCmyk(double, double, double, double)"/>.</summary>
    internal static void FromCmykBytes(byte cyan, byte magenta, byte yellow, byte black, out byte red, out byte green, out byte blue) {
        CmykToRgb(cyan / 255D, magenta / 255D, yellow / 255D, black / 255D, out double r, out double g, out double b);
        red = ToByte(r / 255D); green = ToByte(g / 255D); blue = ToByte(b / 255D);
    }

    /// <summary>Converts components from 0 to 1 with <see cref="FromCmyk(double, double, double, double)"/> to sRGB from 0 to 255 without rounding.</summary>
    internal static void CmykToRgb(double c, double m, double y, double k, out double red, out double green, out double blue) {
        double[] terms = ProcessTerms;
        double my = m * y, cy = c * y, cm = c * m, cmy = cm * y;
        red = Channel(0); green = Channel(16); blue = Channel(32);

        double Channel(int at) {
            ReadOnlySpan<double> t = terms.AsSpan(at, 16);
            return t[0] + t[2] * y + t[4] * m + t[6] * my + t[8] * c + t[10] * cy + t[12] * cm + t[14] * cmy +
                k * (t[1] + t[3] * y + t[5] * m + t[7] * my + t[9] * c + t[11] * cy + t[13] * cm + t[15] * cmy);
        }
    }

    // Interpolating between the solids is a polynomial of the inks. Each term is the change that a set of inks makes beyond
    // what its subsets make: 16 terms for red, then for green and blue.
    private static double[] CreateProcessTerms() {
        var terms = new double[48];
        for (int channel = 0; channel < 3; channel++) {
            int start = channel * 16;
            for (int solid = 0; solid < 16; solid++) terms[start + solid] = ProcessSolids[solid * 3 + channel];
            for (int ink = 1; ink < 16; ink <<= 1)
                for (int solid = 0; solid < 16; solid++)
                    if ((solid & ink) != 0) terms[start + solid] -= terms[start + (solid ^ ink)];
        }
        return terms;
    }

    /// <summary>Converts linear-light sRGB components to encoded sRGB.</summary>
    public static OfficeColor FromLinearSrgb(double red, double green, double blue) =>
        OfficeColor.FromRgb(ToSrgbByte(red), ToSrgbByte(green), ToSrgbByte(blue));

    /// <summary>Mixes two opaque colors by their light instead of by their encoded values.</summary>
    internal static OfficeColor MixLight(OfficeColor from, OfficeColor to, double share) {
        return FromLinearSrgb(Mix(from.R, to.R), Mix(from.G, to.G), Mix(from.B, to.B));

        double Mix(byte start, byte end) {
            double light = OfficeColor.DecodeSrgb(start / 255D);
            return light + (OfficeColor.DecodeSrgb(end / 255D) - light) * share;
        }
    }

    /// <summary>Converts OKLab coordinates to encoded sRGB.</summary>
    public static OfficeColor FromOklab(double lightness, double a, double b) {
        ToLinearSrgbFromOklab(lightness, a, b, out double red, out double green, out double blue);
        return FromLinearSrgb(red, green, blue);
    }

    internal static void ToLinearSrgbFromOklab(double lightness, double a, double b, out double red, out double green, out double blue) {
        double lRoot = lightness + (0.3963377774D * a) + (0.2158037573D * b);
        double mRoot = lightness - (0.1055613458D * a) - (0.0638541728D * b);
        double sRoot = lightness - (0.0894841775D * a) - (1.291485548D * b);
        double l = lRoot * lRoot * lRoot;
        double m = mRoot * mRoot * mRoot;
        double s = sRoot * sRoot * sRoot;
        red = (4.0767416621D * l) - (3.3077115913D * m) + (0.2309699292D * s);
        green = (-1.2684380046D * l) + (2.6097574011D * m) - (0.3413193965D * s);
        blue = (-0.0041960863D * l) - (0.7034186147D * m) + (1.707614701D * s);
    }

    /// <summary>Converts CIE L*a*b* using the D50 reference white to sRGB.</summary>
    public static OfficeColor FromLab(double lightness, double a, double b) =>
        FromLabCore(lightness, a, b, 0.96422D, 1D, 0.82521D, clampAxes: true);

    internal static OfficeColor FromCssLab(double lightness, double a, double b) =>
        FromLabCore(lightness, a, b, 0.96422D, 1D, 0.82521D, clampAxes: false);

    internal static void ToLinearSrgbFromCssLab(double lightness, double a, double b, out double red, out double green, out double blue) =>
        ToLinearSrgbFromLabCore(lightness, a, b, 0.96422D, 1D, 0.82521D, clampAxes: false, out red, out green, out blue);

    /// <summary>Converts CIE L*a*b* using an explicit XYZ reference white to sRGB.</summary>
    public static OfficeColor FromLab(double lightness, double a, double b, double whiteX, double whiteY, double whiteZ) {
        return FromLabCore(lightness, a, b, whiteX, whiteY, whiteZ, clampAxes: true);
    }

    private static OfficeColor FromLabCore(double lightness, double a, double b, double whiteX, double whiteY, double whiteZ, bool clampAxes) {
        ToLinearSrgbFromLabCore(lightness, a, b, whiteX, whiteY, whiteZ, clampAxes, out double red, out double green, out double blue);
        return FromLinearSrgb(red, green, blue);
    }

    private static void ToLinearSrgbFromLabCore(double lightness, double a, double b, double whiteX, double whiteY, double whiteZ, bool clampAxes, out double red, out double green, out double blue) {
        ValidateWhitePoint(whiteX, whiteY, whiteZ);
        double l = Clamp(lightness, 0D, 100D);
        double fy = (l + 16D) / 116D;
        double resolvedA = clampAxes ? Clamp(a, -128D, 127D) : a;
        double resolvedB = clampAxes ? Clamp(b, -128D, 127D) : b;
        double fx = fy + (resolvedA / 500D);
        double fz = fy - (resolvedB / 200D);
        ToLinearSrgbFromXyz(
            whiteX * InverseLabPivot(fx),
            whiteY * InverseLabPivot(fy),
            whiteZ * InverseLabPivot(fz),
            whiteX,
            whiteY,
            whiteZ,
            out red,
            out green,
            out blue);
    }

    internal static void ConvertLabToXyz(double lightness, double a, double b, double whiteX, double whiteY, double whiteZ, out double x, out double y, out double z) {
        ValidateWhitePoint(whiteX, whiteY, whiteZ);
        double l = Clamp(lightness, 0D, 100D);
        double fy = (l + 16D) / 116D;
        double fx = fy + (Clamp(a, -128D, 127D) / 500D);
        double fz = fy - (Clamp(b, -128D, 127D) / 200D);
        x = whiteX * InverseLabPivot(fx);
        y = whiteY * InverseLabPivot(fy);
        z = whiteZ * InverseLabPivot(fz);
    }

    /// <summary>Converts a calibrated gray component and gamma using an explicit XYZ white point.</summary>
    public static OfficeColor FromCalibratedGray(double gray, double whiteX, double whiteY, double whiteZ, double gamma = 1D) {
        ValidateWhitePoint(whiteX, whiteY, whiteZ);
        ValidateGamma(gamma, nameof(gamma));
        double level = Math.Pow(Clamp01(gray), gamma);
        return FromXyz(whiteX * level, whiteY * level, whiteZ * level, whiteX, whiteY, whiteZ);
    }

    /// <summary>
    /// Converts calibrated RGB through per-channel gamma and a nine-value column-major XYZ matrix.
    /// Missing gamma and matrix values use PDF-compatible identity defaults.
    /// </summary>
    public static OfficeColor FromCalibratedRgb(
        double red,
        double green,
        double blue,
        double whiteX,
        double whiteY,
        double whiteZ,
        IReadOnlyList<double>? gamma = null,
        IReadOnlyList<double>? matrix = null) {
        ValidateWhitePoint(whiteX, whiteY, whiteZ);
        double gammaR = Component(gamma, 0, 1D);
        double gammaG = Component(gamma, 1, 1D);
        double gammaB = Component(gamma, 2, 1D);
        ValidateGamma(gammaR, nameof(gamma));
        ValidateGamma(gammaG, nameof(gamma));
        ValidateGamma(gammaB, nameof(gamma));
        double a = Math.Pow(Clamp01(red), gammaR);
        double b = Math.Pow(Clamp01(green), gammaG);
        double c = Math.Pow(Clamp01(blue), gammaB);
        double x = (Component(matrix, 0, 1D) * a) + (Component(matrix, 3, 0D) * b) + (Component(matrix, 6, 0D) * c);
        double y = (Component(matrix, 1, 0D) * a) + (Component(matrix, 4, 1D) * b) + (Component(matrix, 7, 0D) * c);
        double z = (Component(matrix, 2, 0D) * a) + (Component(matrix, 5, 0D) * b) + (Component(matrix, 8, 1D) * c);
        return FromXyz(x, y, z, whiteX, whiteY, whiteZ);
    }

    /// <summary>Converts XYZ values relative to an explicit source white point to sRGB.</summary>
    public static OfficeColor FromXyz(double x, double y, double z, double sourceWhiteX = D65X, double sourceWhiteY = D65Y, double sourceWhiteZ = D65Z) {
        ToLinearSrgbFromXyz(x, y, z, sourceWhiteX, sourceWhiteY, sourceWhiteZ, out double linearRed, out double linearGreen, out double linearBlue);
        return OfficeColor.FromRgb(ToSrgbByte(linearRed), ToSrgbByte(linearGreen), ToSrgbByte(linearBlue));
    }

    internal static void ToLinearSrgbFromXyz(double x, double y, double z, double sourceWhiteX, double sourceWhiteY, double sourceWhiteZ, out double red, out double green, out double blue) {
        ValidateWhitePoint(sourceWhiteX, sourceWhiteY, sourceWhiteZ);
        AdaptToD65(ref x, ref y, ref z, sourceWhiteX, sourceWhiteY, sourceWhiteZ);
        red = (3.2404542D * x) - (1.5371385D * y) - (0.4985314D * z);
        green = (-0.969266D * x) + (1.8760108D * y) + (0.041556D * z);
        blue = (0.0556434D * x) - (0.2040259D * y) + (1.0572252D * z);
    }

    private static readonly double[] LinearBytes = CreateLinearBytes();

    private static double[] CreateLinearBytes() {
        var linear = new double[256];
        for (int value = 0; value < linear.Length; value++) linear[value] = FromSrgb(value / 255D);
        return linear;
    }

    internal static void ConvertRgbToXyz(OfficeColor color, double targetWhiteX, double targetWhiteY, double targetWhiteZ, out double x, out double y, out double z) {
        ValidateWhitePoint(targetWhiteX, targetWhiteY, targetWhiteZ);
        double linearRed = LinearBytes[color.R];
        double linearGreen = LinearBytes[color.G];
        double linearBlue = LinearBytes[color.B];
        x = (0.4124564D * linearRed) + (0.3575761D * linearGreen) + (0.1804375D * linearBlue);
        y = (0.2126729D * linearRed) + (0.7151522D * linearGreen) + (0.072175D * linearBlue);
        z = (0.0193339D * linearRed) + (0.119192D * linearGreen) + (0.9503041D * linearBlue);
        AdaptWhitePoint(ref x, ref y, ref z, D65X, D65Y, D65Z, targetWhiteX, targetWhiteY, targetWhiteZ);
    }

    private static void AdaptToD65(ref double x, ref double y, ref double z, double whiteX, double whiteY, double whiteZ) {
        AdaptWhitePoint(ref x, ref y, ref z, whiteX, whiteY, whiteZ, D65X, D65Y, D65Z);
    }

    private static void AdaptWhitePoint(ref double x, ref double y, ref double z, double sourceWhiteX, double sourceWhiteY, double sourceWhiteZ, double targetWhiteX, double targetWhiteY, double targetWhiteZ) {
        if (NearlyEqual(sourceWhiteX, targetWhiteX) && NearlyEqual(sourceWhiteY, targetWhiteY) && NearlyEqual(sourceWhiteZ, targetWhiteZ)) return;
        double sourceL = (0.8951D * sourceWhiteX) + (0.2664D * sourceWhiteY) - (0.1614D * sourceWhiteZ);
        double sourceM = (-0.7502D * sourceWhiteX) + (1.7135D * sourceWhiteY) + (0.0367D * sourceWhiteZ);
        double sourceS = (0.0389D * sourceWhiteX) - (0.0685D * sourceWhiteY) + (1.0296D * sourceWhiteZ);
        double targetL = (0.8951D * targetWhiteX) + (0.2664D * targetWhiteY) - (0.1614D * targetWhiteZ);
        double targetM = (-0.7502D * targetWhiteX) + (1.7135D * targetWhiteY) + (0.0367D * targetWhiteZ);
        double targetS = (0.0389D * targetWhiteX) - (0.0685D * targetWhiteY) + (1.0296D * targetWhiteZ);
        double l = ((0.8951D * x) + (0.2664D * y) - (0.1614D * z)) * (targetL / sourceL);
        double m = ((-0.7502D * x) + (1.7135D * y) + (0.0367D * z)) * (targetM / sourceM);
        double s = ((0.0389D * x) - (0.0685D * y) + (1.0296D * z)) * (targetS / sourceS);
        x = (0.9869929D * l) - (0.1470543D * m) + (0.1599627D * s);
        y = (0.4323053D * l) + (0.5183603D * m) + (0.0492912D * s);
        z = (-0.0085287D * l) + (0.0400428D * m) + (0.9684867D * s);
    }

    private static double InverseLabPivot(double value) {
        double cube = value * value * value;
        return cube > 216D / 24389D ? cube : (116D * value - 16D) / 903.3D;
    }

    private static byte ToSrgbByte(double linear) {
        if (!(linear > 0D)) return 0;
        if (linear >= 1D) return 255;
        int value = SrgbByteTable.First[(int)(linear * SrgbByteTable.Bins)];
        while (value < 255 && linear >= SrgbByteTable.Minimum[value + 1]) value++;
        return (byte)value;
    }

    /// <summary>The smallest linear value of every encoded byte, so that encoding needs no power function.</summary>
    private static class SrgbByteTable {
        internal const int Bins = 4096;
        internal static readonly double[] Minimum = CreateMinimum();
        internal static readonly byte[] First = CreateFirst();

        private static double[] CreateMinimum() {
            var minimum = new double[256];
            for (int value = 1; value < minimum.Length; value++) {
                double estimate = FromSrgb((value - 0.5D) / 255D);
                double below = estimate * (1D - 1E-6D), reached = estimate * (1D + 1E-6D);
                while (true) {
                    double middle = below + (reached - below) / 2D;
                    if (middle <= below || middle >= reached) break;
                    if (ToByte(ToSrgb(middle)) >= value) reached = middle; else below = middle;
                }
                minimum[value] = reached;
            }
            return minimum;
        }

        private static byte[] CreateFirst() {
            var first = new byte[Bins];
            int value = 0;
            for (int bin = 0; bin < Bins; bin++) {
                while (value < 255 && bin / (double)Bins >= Minimum[value + 1]) value++;
                first[bin] = (byte)value;
            }
            return first;
        }
    }

    internal static double ToSrgb(double linear) => linear <= 0.0031308D ? 12.92D * linear : (1.055D * Math.Pow(Math.Max(0D, linear), 1D / 2.4D)) - 0.055D;
    internal static double FromSrgb(double value) => value <= 0.04045D ? value / 12.92D : Math.Pow((value + 0.055D) / 1.055D, 2.4D);
    private static byte ToByte(double value) => (byte)Math.Round(Clamp01(value) * 255D);
    private static double Component(IReadOnlyList<double>? values, int index, double fallback) => values != null && index < values.Count ? values[index] : fallback;
    private static double Clamp01(double value) => Clamp(value, 0D, 1D);
    private static double Clamp(double value, double minimum, double maximum) => value < minimum ? minimum : value > maximum ? maximum : value;
    private static bool NearlyEqual(double left, double right) => Math.Abs(left - right) <= 0.00001D;
    private static void ValidateWhitePoint(double x, double y, double z) {
        if (!IsFinite(x) || !IsFinite(y) || !IsFinite(z) || x <= 0D || y <= 0D || z <= 0D) throw new ArgumentOutOfRangeException(nameof(x), "XYZ white-point components must be finite and positive.");
    }
    private static void ValidateGamma(double value, string name) {
        if (!IsFinite(value) || value <= 0D) throw new ArgumentOutOfRangeException(name, "Color-space gamma must be finite and positive.");
    }
    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
