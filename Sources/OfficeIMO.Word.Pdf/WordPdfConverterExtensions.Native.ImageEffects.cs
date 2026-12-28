using OfficeIMO.Drawing;
using static OfficeIMO.Word.OpenXml.WordXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>How a picture changes the stored pixels before it is drawn.</summary>
    private sealed class NativePictureEffects {
        internal List<Func<OfficeColor, OfficeColor>> Steps { get; } = new();
        /// <summary>The color changes at the start of <see cref="Steps"/>. Word makes them before every other effect, wherever they are stored.</summary>
        internal int ColorChanges { get; set; }
        internal List<string> Unsupported { get; } = new();
    }

    private static NativePictureEffects? ReadNativePictureEffects(OfficeXmlNode blip, OfficeXmlNode vmlImageData) {
        var effects = new NativePictureEffects();
        if (!blip.IsNone) ReadNativeBlipEffects(blip, effects);
        if (!vmlImageData.IsNone) ReadNativeVmlImageEffects(vmlImageData, effects);
        return effects.Steps.Count == 0 && effects.Unsupported.Count == 0 ? null : effects;
    }

    private static void ReadNativeBlipEffects(OfficeXmlNode blip, NativePictureEffects effects) {
        foreach (OfficeXmlNode effect in blip.Elements()) {
            if (effect.NamespaceId != A || effect.LocalName == "extLst") continue;
            switch (effect.LocalName) {
                case "lum":
                    double contrast = Math.Max(-1D, Math.Min(1D, ReadNativeRelativeEdge(effect, "contrast")));
                    // Full contrast leaves two levels, which the steepest finite gain gives as well.
                    double gain = contrast > 0D ? 1D / Math.Max(1D - contrast, 1D / 256D) : 1D + contrast;
                    AddNativeGainEffect(effects, gain, ReadNativeRelativeEdge(effect, "bright") / 2D);
                    break;
                case "grayscl":
                    effects.Steps.Add(color => NativeGray(color, NativeLuminance(color)));
                    break;
                case "biLevel":
                    double threshold = ReadNativeRelativeEdge(effect, "thresh") * 255D;
                    effects.Steps.Add(color => NativeGray(color, NativeLuminance(color) >= threshold ? 255D : 0D));
                    break;
                case "duotone":
                    OfficeXmlNode[] ends = effect.Elements().Where(node => node.NamespaceId == A).ToArray();
                    IReadOnlyDictionary<string, OfficeColor> theme = GetNativeDrawingThemeColors(blip);
                    if (ends.Length != 2 || !TryGetNativeDrawingColor(ends[0], out OfficeColor dark, theme) ||
                        !TryGetNativeDrawingColor(ends[1], out OfficeColor light, theme)) {
                        effects.Unsupported.Add("duotone");
                        break;
                    }
                    effects.Steps.Add(color => {
                        double share = NativeLuminance(color) / 255D;
                        return OfficeColor.FromRgba(NativeChannel(dark.R + (light.R - dark.R) * share), NativeChannel(dark.G + (light.G - dark.G) * share),
                            NativeChannel(dark.B + (light.B - dark.B) * share), color.A);
                    });
                    break;
                case "alphaModFix":
                    double opacity = Math.Max(0D, Math.Min(1D, (effect.Int32Attr("amt") ?? 100000) / 100000D));
                    if (opacity < 1D) effects.Steps.Add(color => OfficeColor.FromRgba(color.R, color.G, color.B, NativeChannel(color.A * opacity)));
                    break;
                case "clrChange":
                    IReadOnlyDictionary<string, OfficeColor> colors = GetNativeDrawingThemeColors(blip);
                    if (!TryGetNativeDrawingColor(effect.Child(A, "clrFrom"), out OfficeColor from, colors) ||
                        !TryGetNativeDrawingColor(effect.Child(A, "clrTo"), out OfficeColor to, colors)) {
                        effects.Unsupported.Add("clrChange");
                        break;
                    }
                    // Without the alpha, the color changes at every transparency, which the pixel keeps.
                    bool useAlpha = WordXml.ParseBoolean(effect.Attr("useA")) != false;
                    effects.Steps.Insert(effects.ColorChanges++, color => color.R == from.R && color.G == from.G && color.B == from.B && (!useAlpha || color.A == from.A)
                        ? OfficeColor.FromRgba(to.R, to.G, to.B, useAlpha ? to.A : color.A) : color);
                    break;
                default:
                    effects.Unsupported.Add(effect.LocalName);
                    break;
            }
        }
    }

    private static void ReadNativeVmlImageEffects(OfficeXmlNode imageData, NativePictureEffects effects) {
        double gain = ParseNativeVmlFraction(GetNativeOpenXmlAttribute(imageData, "gain")) ?? 1D;
        double blackLevel = ParseNativeVmlFraction(GetNativeOpenXmlAttribute(imageData, "blacklevel")) ?? 0D;
        AddNativeGainEffect(effects, Math.Max(0D, gain), blackLevel);
        if (ParseNativeVmlFraction(GetNativeOpenXmlAttribute(imageData, "gamma")) is double gamma && gamma > 0D && gamma != 1D) {
            double Curve(byte channel) => Math.Pow(channel / 255D, 1D / gamma) * 255D;
            effects.Steps.Add(color => OfficeColor.FromRgba(NativeChannel(Curve(color.R)), NativeChannel(Curve(color.G)), NativeChannel(Curve(color.B)), color.A));
        }
        bool twoLevels = ParseNativeVmlBoolean(GetNativeOpenXmlAttribute(imageData, "bilevel")) == true;
        if (twoLevels) effects.Steps.Add(color => NativeGray(color, NativeLuminance(color) >= 127.5D ? 255D : 0D));
        else if (ParseNativeVmlBoolean(GetNativeOpenXmlAttribute(imageData, "grayscale")) == true) effects.Steps.Add(color => NativeGray(color, NativeLuminance(color)));
        if (GetNativeOpenXmlAttribute(imageData, "chromakey") != null) effects.Unsupported.Add("chromakey");
    }

    /// <summary>Brightness and contrast: the gain works around the middle of the range, and the black level moves the middle before and after it.</summary>
    private static void AddNativeGainEffect(NativePictureEffects effects, double gain, double blackLevel) {
        if (gain == 1D && blackLevel == 0D) return;
        var levels = new byte[256];
        for (int level = 0; level < levels.Length; level++)
            levels[level] = NativeChannel((gain * (level / 255D - .5D + blackLevel) + .5D + blackLevel) * 255D);
        effects.Steps.Add(color => OfficeColor.FromRgba(levels[color.R], levels[color.G], levels[color.B], color.A));
    }

    private static double NativeLuminance(OfficeColor color) => color.R * .2126D + color.G * .7152D + color.B * .0722D;

    private static byte NativeChannel(double value) => (byte)Math.Max(0D, Math.Min(255D, Math.Round(value)));

    private static OfficeColor NativeGray(OfficeColor color, double level) {
        byte channel = NativeChannel(level);
        return OfficeColor.FromRgba(channel, channel, channel, color.A);
    }

    /// <summary>The most pixels that the effects of one picture may read together, the measure that metafile pictures have too.</summary>
    private const long MaximumNativeEffectPixels = 8 * OfficeRasterGuards.MaxPixels;

    /// <summary>
    /// Recolors prepared picture bytes as the picture asks. Photos stay JPEG unless the effect makes parts of them
    /// transparent. Vector pictures, unknown effects and more effects than a picture of its size may have keep the stored
    /// colors and leave a warning.
    /// </summary>
    private static byte[] ApplyNativePictureEffects(byte[] bytes, OfficeXmlNode blip, OfficeXmlNode vmlImageData,
        WordPdfExportOptions? options, string source, CancellationToken cancellationToken) {
        NativePictureEffects? effects = ReadNativePictureEffects(blip, vmlImageData);
        if (effects == null) return bytes;
        OfficeXmlNode owner = blip.IsNone ? vmlImageData : blip;
        // Layout prepares the same picture several times, so the first result is kept for the export.
        if (options != null && options.RecoloredImages.TryGetValue(owner, out var known) && known.Source.AsSpan().SequenceEqual(bytes)) return known.Result;
        bool vector = PdfCore.PdfDocument.IsSvgImage(bytes, out _);
        if (options != null && (vector || effects.Unsupported.Count > 0) && options.DiagnosedImageEffects.Add(owner))
            AddNativeExportWarning(options, "native-image-effect-unsupported", source, vector
                ? "A color effect on a vector picture was not applied; the picture keeps its stored colors."
                : "Picture effects that are not supported were not applied: " + string.Join(", ", effects.Unsupported.Distinct()) + ".");
        if (vector || effects.Steps.Count == 0) return bytes;
        if (!OfficeRasterImageDecoder.TryDecode(bytes, out OfficeRasterImage? image, cancellationToken: cancellationToken) || image == null) return bytes;
        if ((long)image.Width * image.Height * effects.Steps.Count > MaximumNativeEffectPixels) {
            if (options != null) {
                options.RecoloredImages[owner] = (bytes, bytes);
                if (options.DiagnosedImageEffects.Add(owner)) AddNativeExportWarning(options, "native-image-effect-unsupported", source,
                    "The effects of a picture were not applied because there are too many of them for its size; the picture keeps its stored colors.");
            }
            return bytes;
        }

        bool transparent = false;
        OfficeRasterImage recolored = OfficeRasterFilters.Map(image, (color, _, _) => {
            foreach (Func<OfficeColor, OfficeColor> step in effects.Steps) color = step(color);
            transparent |= color.A < 255;
            return color;
        }, cancellationToken);
        bool photo = bytes.Length > 2 && bytes[0] == 0xFF && bytes[1] == 0xD8;
        byte[] result = photo && !transparent
            ? OfficeJpegWriter.WriteRgba(recolored.Width, recolored.Height, recolored.PixelBuffer, recolored.RowLength, 90)
            : OfficePngWriter.Encode(recolored, cancellationToken: cancellationToken);
        if (options != null) options.RecoloredImages[owner] = (bytes, result);
        return result;
    }
}
