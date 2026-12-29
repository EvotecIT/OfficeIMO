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
        /// <summary>Whether a color change makes parts of the picture transparent, down to the page behind it.</summary>
        internal bool ClearsPixels { get; set; }
        /// <summary>Whether recoloring two colors and then mixing them differs from recoloring their mixture. Clipped levels set this as they occur.</summary>
        internal bool BendsMixtures { get; set; }
        /// <summary>Whether neighbouring colors can become very different ones, which a gradient between recolored ends does not show.</summary>
        internal bool SplitsColors { get; set; }
        /// <summary>The opacity of the whole picture, after the other effects.</summary>
        internal double Opacity { get; set; } = 1D;
        internal bool Any => Steps.Count > 0 || Opacity < 1D;
        internal List<string> Unsupported { get; } = new();
    }

    private static NativePictureEffects? ReadNativePictureEffects(OfficeXmlNode blip, OfficeXmlNode vmlImageData) {
        var effects = new NativePictureEffects();
        if (!blip.IsNone) ReadNativeBlipEffects(blip, effects);
        if (!vmlImageData.IsNone) ReadNativeVmlImageEffects(vmlImageData, effects);
        return effects.Any || effects.Unsupported.Count > 0 ? effects : null;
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
                    AddNativeThresholdEffect(effects, threshold);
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
                    effects.Opacity *= Math.Max(0D, Math.Min(1D, (effect.Int32Attr("amt") ?? 100000) / 100000D));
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
                    effects.ClearsPixels |= useAlpha && to.A < from.A;
                    effects.BendsMixtures = effects.SplitsColors = true;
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
            effects.BendsMixtures = true;
            double Curve(byte channel) => Math.Pow(channel / 255D, 1D / gamma) * 255D;
            effects.Steps.Add(color => OfficeColor.FromRgba(NativeChannel(Curve(color.R)), NativeChannel(Curve(color.G)), NativeChannel(Curve(color.B)), color.A));
        }
        bool twoLevels = ParseNativeVmlBoolean(GetNativeOpenXmlAttribute(imageData, "bilevel")) == true;
        if (twoLevels) AddNativeThresholdEffect(effects, 127.5D);
        else if (ParseNativeVmlBoolean(GetNativeOpenXmlAttribute(imageData, "grayscale")) == true) effects.Steps.Add(color => NativeGray(color, NativeLuminance(color)));
        if (GetNativeOpenXmlAttribute(imageData, "chromakey") != null) effects.Unsupported.Add("chromakey");
    }

    private static void AddNativeThresholdEffect(NativePictureEffects effects, double threshold) {
        effects.BendsMixtures = effects.SplitsColors = true;
        effects.Steps.Add(color => NativeGray(color, NativeLuminance(color) >= threshold ? 255D : 0D));
    }

    /// <summary>Brightness and contrast: the gain works around the middle of the range, and the black level moves the middle before and after it.</summary>
    private static void AddNativeGainEffect(NativePictureEffects effects, double gain, double blackLevel) {
        if (gain == 1D && blackLevel == 0D) return;
        var levels = new byte[256];
        var clipped = new bool[256];
        for (int level = 0; level < levels.Length; level++) {
            double value = (gain * (level / 255D - .5D + blackLevel) + .5D + blackLevel) * 255D;
            levels[level] = NativeChannel(value);
            clipped[level] = value is < -.5D or > 255.5D;
        }
        effects.Steps.Add(color => {
            if (clipped[color.R] || clipped[color.G] || clipped[color.B]) effects.BendsMixtures = true;
            return OfficeColor.FromRgba(levels[color.R], levels[color.G], levels[color.B], color.A);
        });
    }

    private static double NativeLuminance(OfficeColor color) => color.R * .2126D + color.G * .7152D + color.B * .0722D;

    private static byte NativeChannel(double value) => (byte)Math.Max(0D, Math.Min(255D, Math.Round(value)));

    private static OfficeColor NativeGray(OfficeColor color, double level) {
        byte channel = NativeChannel(level);
        return OfficeColor.FromRgba(channel, channel, channel, color.A);
    }

    /// <summary>The most pixels and vector colors that the effects of one picture may read together, the measure that metafile pictures have too.</summary>
    private const long MaximumNativeEffectPixels = 8 * OfficeRasterGuards.MaxPixels;

    /// <summary>
    /// Recolors prepared picture bytes as the picture asks. Photos stay JPEG unless the effect makes parts of them
    /// transparent, and vector pictures stay vectors unless recoloring their parts would show other colors than recoloring
    /// the finished picture. Unknown effects and more
    /// effects than a picture of its size may have keep the stored colors and leave a warning.
    /// </summary>
    private static byte[] ApplyNativePictureEffects(byte[] bytes, OfficeXmlNode blip, OfficeXmlNode vmlImageData,
        WordPdfExportOptions? options, string source, CancellationToken cancellationToken) {
        NativePictureEffects? effects = ReadNativePictureEffects(blip, vmlImageData);
        if (effects == null) return bytes;
        OfficeXmlNode owner = blip.IsNone ? vmlImageData : blip;
        // Layout prepares the same picture several times, so the first result is kept for the export.
        if (options != null && options.RecoloredImages.TryGetValue(owner, out var known) && known.Source.AsSpan().SequenceEqual(bytes)) return known.Result;
        if (options != null && effects.Unsupported.Count > 0 && options.DiagnosedImageEffects.Add(owner))
            AddNativeExportWarning(options, "native-image-effect-unsupported", source,
                "Picture effects that are not supported were not applied: " + string.Join(", ", effects.Unsupported.Distinct()) + ".");
        if (!effects.Any) return bytes;
        long pixels = MaximumNativeEffectPixels;
        byte[]? result;
        if (!PdfCore.PdfDocument.IsSvgImage(bytes, out _)) {
            result = RecolorNativePixels(bytes, effects, effects.Opacity, ref pixels, cancellationToken);
        } else if (effects.ClearsPixels || !TryRecolorNativeVectors(bytes, effects, ref pixels, out result, cancellationToken)) {
            // A cleared color shows the page and not the shapes that it covers, so it is cleared in the finished picture.
            result = PdfCore.PdfDocument.TryPrepareImageBytes(bytes, cancellationToken, out byte[] drawn, out _, out _, out _)
                ? RecolorNativePixels(drawn, effects, effects.Opacity, ref pixels, cancellationToken) : null;
        }
        if (result == null && options != null && options.DiagnosedImageEffects.Add(owner))
            AddNativeExportWarning(options, "native-image-effect-unsupported", source, pixels < 0L
                ? "The effects of a picture were not applied because there are too many of them for its size; the picture keeps its stored colors."
                : "The effects of a picture were not applied because it could not be recolored; the picture keeps its stored colors.");
        result ??= bytes;
        if (options != null) options.RecoloredImages[owner] = (bytes, result);
        return result;
    }

    /// <summary>Recolors an encoded raster picture, or returns null when it cannot be read or the remaining <paramref name="pixels"/> do not suffice.</summary>
    private static byte[]? RecolorNativePixels(byte[] bytes, NativePictureEffects effects, double opacity, ref long pixels,
        CancellationToken cancellationToken, bool keepPhoto = true) {
        if (pixels < 0L || !OfficeRasterImageDecoder.TryDecode(bytes, out OfficeRasterImage? image, cancellationToken: cancellationToken) || image == null) return null;
        pixels -= (long)image.Width * image.Height * Math.Max(1, effects.Steps.Count);
        if (pixels < 0L) return null;
        bool transparent = false;
        OfficeRasterImage recolored = OfficeRasterFilters.Map(image, (color, _, _) => {
            foreach (Func<OfficeColor, OfficeColor> step in effects.Steps) color = step(color);
            if (opacity < 1D) color = OfficeColor.FromRgba(color.R, color.G, color.B, NativeChannel(color.A * opacity));
            transparent |= color.A < 255;
            return color;
        }, cancellationToken);
        bool photo = keepPhoto && bytes.Length > 2 && bytes[0] == 0xFF && bytes[1] == 0xD8;
        return photo && !transparent
            ? OfficeJpegWriter.WriteRgba(recolored.Width, recolored.Height, recolored.PixelBuffer, recolored.RowLength, 90)
            : OfficePngWriter.Encode(recolored, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Recolors the shapes, text and pictures of an SVG picture. Returns false when the recolored drawing cannot be kept as
    /// vectors, as when shapes show through others and the effects treat the mixture unlike its parts;
    /// <paramref name="result"/> is null when the remaining <paramref name="pixels"/> do not suffice for its colors and pictures.
    /// </summary>
    private static bool TryRecolorNativeVectors(byte[] svg, NativePictureEffects effects, ref long pixels, out byte[]? result, CancellationToken cancellationToken) {
        result = null;
        long remaining = pixels;
        OfficeDrawing drawing = PdfCore.PdfSvgImageReader.Read(svg, cancellationToken: cancellationToken);
        if (effects.Steps.Count > 0) {
            bool mixes = MixesNativeColors(drawing, effects.SplitsColors);
            if (effects.BendsMixtures && mixes) return false;
            long colors = 0L;
            drawing.MapColors(color => { colors++; return color; }, _ => null);
            pixels = remaining -= colors * effects.Steps.Count;
            if (pixels < 0L) return true;
            drawing = drawing.MapColors(color => {
                cancellationToken.ThrowIfCancellationRequested();
                foreach (Func<OfficeColor, OfficeColor> step in effects.Steps) color = step(color);
                return color;
            }, image => RecolorNativePixels(image, effects, 1D, ref remaining, cancellationToken, keepPhoto: false));
            pixels = remaining;
            if (pixels < 0L) return true;
            // Clipped levels show only while the colors are mapped.
            if (effects.BendsMixtures && mixes) return false;
        }
        if (effects.Opacity < 1D) {
            // The picture fades as a whole: shapes that cover others still hide them.
            drawing = new OfficeDrawing(drawing.Width, drawing.Height).AddEffectDrawing(drawing, OfficeTransform.Identity, effects.Opacity);
        }
        byte[] recoloredSvg = OfficeMetafileSvgConverter.CopyOmitted(svg, OfficeDrawingSvgExporter.ToSvgBytes(drawing, cancellationToken: cancellationToken));
        try {
            PdfCore.PdfSvgImageReader.Read(recoloredSvg, cancellationToken: cancellationToken);
        } catch (NotSupportedException) {
            return false;
        }
        result = recoloredSvg;
        return true;
    }

    /// <summary>Whether the drawing shows colors that none of its parts has, where one shape shows through another or along a gradient.</summary>
    private static bool MixesNativeColors(OfficeDrawing drawing, bool gradients) {
        return OfficeSvgDrawingReader.ContainsTranslucentFilterPaint(drawing) || drawing.Elements.Any(Mixes);

        bool Mixes(OfficeDrawingElement element) => element switch {
            OfficeDrawingShape { Shape: var shape } => gradients && (shape.FillGradient ?? shape.StrokeGradient) != null ||
                gradients && (shape.FillRadialGradient ?? shape.StrokeRadialGradient) != null,
            OfficeDrawingGroup group => group.InnerDrawing.Elements.Any(Mixes),
            OfficeDrawingEffectGroup effect => effect.BlendMode != OfficeBlendMode.Normal || effect.InnerDrawing.Elements.Any(Mixes),
            OfficeDrawingTilingPattern pattern => pattern.InnerTile.Elements.Any(Mixes),
            _ => false
        };
    }
}
