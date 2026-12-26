namespace OfficeIMO.Drawing;

internal static partial class OfficeTiffCodec {
    private static void ConvertUnsigned16Pixel(
        byte[] source, int offset, bool littleEndian, int photometric, int maximum,
        int alphaIndex, int alphaKind, double[]? colorComponents,
        int scale, out int red, out int green, out int blue, out int alpha) {
        int alphaSample = alphaIndex >= 0
            ? ReadUInt16(source, offset + alphaIndex * 2, littleEndian)
            : maximum;
        alpha = QuantizeUnsigned16Component(alphaSample / (double)maximum, scale);

        // Keep sample and associated-alpha precision until the final RGBA projection
        // or ICC transform. Rounding alpha to eight bits first can erase low alpha.
        double Component(int channel) {
            if (alphaKind == 1 && alphaSample == 0) return 0D;
            double denominator = alphaKind == 1 ? alphaSample : maximum;
            return Math.Min(1D, ReadUInt16(source, offset + channel * 2, littleEndian) / denominator);
        }

        if (photometric == 0 || photometric == 1) {
            double gray = Component(0);
            if (photometric == 0) gray = 1D - gray;
            if (colorComponents != null) colorComponents[0] = gray;
            red = green = blue = QuantizeUnsigned16Component(gray, scale);
        } else if (photometric == 2 || photometric == 6) {
            double r = Component(0), g = Component(1), b = Component(2);
            if (colorComponents != null) {
                colorComponents[0] = r; colorComponents[1] = g; colorComponents[2] = b;
            }
            red = QuantizeUnsigned16Component(r, scale);
            green = QuantizeUnsigned16Component(g, scale);
            blue = QuantizeUnsigned16Component(b, scale);
        } else {
            double c = Component(0), m = Component(1), y = Component(2), k = Component(3);
            if (colorComponents != null) {
                colorComponents[0] = c; colorComponents[1] = m;
                colorComponents[2] = y; colorComponents[3] = k;
            }
            // Preserve the ordinary decoder's device-CMYK approximation. XPS
            // requires a usable CMYK ICC profile before accepting these pixels.
            int black = QuantizeUnsigned16Component(k, scale);
            red = scale - Math.Min(scale, QuantizeUnsigned16Component(c, scale) + black);
            green = scale - Math.Min(scale, QuantizeUnsigned16Component(m, scale) + black);
            blue = scale - Math.Min(scale, QuantizeUnsigned16Component(y, scale) + black);
        }
    }

    private static int QuantizeUnsigned16Component(double value, int scale) =>
        (int)Math.Floor(value * scale + 0.5D);
}
