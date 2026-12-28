namespace OfficeIMO.Drawing;

/// <summary>
/// The colour changes DrawingML stores for a picture, applied to its pixels in their order. ECMA-376 describes them in words:
/// brightness shifts all colours towards white or black, contrast moves them apart or together, and duotone mixes two colours by luminance.
/// </summary>
internal sealed class OfficePictureColorEffects {
    private const int JpegQuality = 92;
    private readonly List<Func<OfficeColor, OfficeColor>> _steps = new();

    internal bool IsEmpty => _steps.Count == 0;

    /// <summary>Tells these changes from others, so that the result for a picture can be used again.</summary>
    internal string Key { get; private set; } = string.Empty;

    /// <summary>Changes brightness and contrast, both from -1 to 1.</summary>
    internal OfficePictureColorEffects AddLuminance(double brightness, double contrast) {
        brightness = Limit(brightness);
        contrast = Limit(contrast);
        if (brightness == 0D && contrast == 0D) return this;
        // Full contrast leaves only black and white. Half of the brightness is the shift, as in the gain and black level
        // that Office writes for the same picture in its older formats: washing out keeps white white.
        double gain = contrast < 0D ? 1D + contrast : 1D / Math.Max(1D / 255D, 1D - contrast), shift = 127.5D + brightness * 127.5D;
        var table = new byte[256];
        for (int i = 0; i < table.Length; i++) table[i] = Channel((i - 127.5D) * gain + shift);
        Key += $"lum {brightness:R} {contrast:R}" + ";";
        _steps.Add(color => OfficeColor.FromRgba(table[color.R], table[color.G], table[color.B], color.A));
        return this;
    }

    internal OfficePictureColorEffects AddGrayscale() {
        Key += "gray" + ";";
        _steps.Add(color => { byte gray = Channel(Luminance(color)); return OfficeColor.FromRgba(gray, gray, gray, color.A); });
        return this;
    }

    /// <summary>Makes what is at least as light as the threshold, from 0 to 1, white and the rest black.</summary>
    internal OfficePictureColorEffects AddBlackAndWhite(double threshold) {
        double limit = threshold * 255D;
        Key += $"bw {threshold:R}" + ";";
        _steps.Add(color => { byte tone = Luminance(color) >= limit ? (byte)255 : (byte)0; return OfficeColor.FromRgba(tone, tone, tone, color.A); });
        return this;
    }

    /// <summary>Replaces black by one colour, white by another and everything between them by their mixtures.</summary>
    internal OfficePictureColorEffects AddDuotone(OfficeColor dark, OfficeColor light) {
        Key += $"duo {dark.ToHex()} {light.ToHex()}" + ";";
        _steps.Add(color => {
            double share = Luminance(color) / 255D;
            byte Mix(byte from, byte to) => Channel(from + (to - from) * share);
            return OfficeColor.FromRgba(Mix(dark.R, light.R), Mix(dark.G, light.G), Mix(dark.B, light.B), Channel(color.A * Mix(dark.A, light.A) / 255D));
        });
        return this;
    }

    /// <summary>Replaces one colour, which is how a picture gets a transparent colour.</summary>
    internal OfficePictureColorEffects AddReplacement(OfficeColor from, OfficeColor to, bool useAlpha) {
        Key += $"change {from.ToHex()} {to.ToHex()} {useAlpha}" + ";";
        _steps.Add(color => color.R != from.R || color.G != from.G || color.B != from.B || useAlpha && color.A != from.A ? color
            : OfficeColor.FromRgba(to.R, to.G, to.B, useAlpha ? to.A : color.A));
        return this;
    }

    /// <summary>Paints the whole picture in one colour and keeps its transparency.</summary>
    internal OfficePictureColorEffects AddSolid(OfficeColor solid) {
        Key += $"solid {solid.ToHex()}" + ";";
        _steps.Add(color => OfficeColor.FromRgba(solid.R, solid.G, solid.B, color.A));
        return this;
    }

    internal OfficeColor Apply(OfficeColor color) {
        foreach (Func<OfficeColor, OfficeColor> step in _steps) color = step(color);
        return color;
    }

    /// <summary>Applies the changes to an encoded picture. Returns null when its pixels cannot be read.</summary>
    internal byte[]? Apply(byte[] image, CancellationToken token) => Map(image, Apply, token, out _);

    /// <summary>Replaces the colours of an encoded picture. A photograph stays a JPEG, everything else becomes a PNG.</summary>
    internal static byte[]? Map(byte[] image, Func<OfficeColor, OfficeColor> map, CancellationToken token, out bool transparent) {
        transparent = false;
        if (!OfficeRasterImageDecoder.TryDecode(image, out OfficeRasterImage? source, null, token) || source == null) return null;
        bool sees = false;
        // The decoded copy belongs to this method. Changing it in place lets pictures as large as the decoder reads through.
        for (int y = 0; y < source.Height; y++) {
            token.ThrowIfCancellationRequested();
            for (int x = 0; x < source.Width; x++) {
                OfficeColor mapped = map(source.GetPixel(x, y));
                sees |= mapped.A < 255;
                source.SetPixel(x, y, mapped);
            }
        }
        transparent = sees;
        bool photograph = !sees && OfficeImageReader.TryIdentifyByContent(image, null, out OfficeImageInfo info) && info.Format == OfficeImageFormat.Jpeg;
        return photograph
            ? source.ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions { Jpeg = new OfficeJpegEncodeOptions { Quality = JpegQuality } }, token)
            : source.ToBytes(OfficeImageExportFormat.Png, null, token);
    }

    private static double Limit(double value) => Math.Max(-1D, Math.Min(1D, value));
    private static double Luminance(OfficeColor color) => (color.R * 2126 + color.G * 7152 + color.B * 722) / 10000D;
    private static byte Channel(double value) => (byte)Math.Max(0D, Math.Min(255D, Math.Round(value)));
}
