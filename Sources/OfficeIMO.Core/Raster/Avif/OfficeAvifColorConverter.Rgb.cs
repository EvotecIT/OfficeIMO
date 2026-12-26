namespace OfficeIMO.Drawing;

internal static partial class OfficeAvifColorConverter {
    /// <summary>Converts OS-decoded source RGB samples to sRGB once, after the codec has reconstructed YUV.</summary>
    /// <returns>True when a PQ or HLG picture was tone-mapped.</returns>
    internal static bool ConvertRgbToSrgb(OfficeRasterImage image, ushort primaries, ushort transfer, CancellationToken token) {
        if (primaries is 1 or 2 && transfer is 2 or 13) return false;
        if (!OfficeCodedColorConverter.IsSupported(primaries, transfer))
            throw new NotSupportedException("HEIF nclx primaries or transfer function is outside the supported subset.");
        var converter = new OfficeCodedColorConverter(primaries, transfer);
        bool hdr = OfficeCodedColorConverter.IsHdr(transfer);
        byte[] rgba = image.PixelBuffer;
        for (int pass = hdr ? 0 : 1; pass < 2; pass++) {
            for (int i = 0; i < rgba.Length; i += 4) {
                if ((i & 16383) == 0) token.ThrowIfCancellationRequested();
                double r = rgba[i] / 255D, g = rgba[i + 1] / 255D, b = rgba[i + 2] / 255D;
                if (pass == 0) {
                    if (rgba[i + 3] > 0) converter.Measure(r, g, b);
                } else {
                    converter.Convert(ref r, ref g, ref b);
                    rgba[i] = (byte)Channel(r, 255); rgba[i + 1] = (byte)Channel(g, 255); rgba[i + 2] = (byte)Channel(b, 255);
                }
            }
        }
        return hdr;
    }
}
