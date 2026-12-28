using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    /// <summary>The bytes of a picture as they are drawn: with its colour changes, or as stored when there are none or its pixels cannot be read.</summary>
    /// <param name="picture">The picture.</param>
    /// <param name="bytes">The stored picture, which may be SVG.</param>
    /// <param name="context">Surroundings of the picture.</param>
    /// <param name="fallback">Reads the raster copy that is stored with an SVG picture.</param>
    internal static byte[] RecolorPicture(PowerPointImage picture, byte[] bytes, PowerPointShapePaintContext context, Func<byte[]?>? fallback = null) =>
        RecolorPicture(PictureBlip(picture), picture, bytes, context, fallback);

    private static byte[] RecolorPicture(OfficeXmlNode blip, PowerPointShape shape, byte[] bytes, PowerPointShapePaintContext context, Func<byte[]?>? fallback = null) {
        var left = new List<string>();
        OfficePictureColorEffects effects = ReadPictureColors(blip, shape.OwnerSlide, left);
        foreach (string effect in left) ReportPictureRecolor(effect, shape, context);
        if (effects.IsEmpty) return bytes;

        byte[]? recolored = context.Recolor(bytes, effects, context.CancellationToken);
        if (recolored == null && fallback?.Invoke() is { Length: > 0 } raster) recolored = context.Recolor(raster, effects, context.CancellationToken);
        if (recolored != null) return recolored;
        foreach (OfficeXmlNode effect in blip.Children())
            if (effect.NamespaceId == D && effect.LocalName is not ("alphaModFix" or "extLst") && !left.Contains(effect.LocalName)) ReportPictureRecolor(effect.LocalName, shape, context);
        return bytes;
    }

    internal static OfficePictureColorEffects ReadPictureColors(OfficeXmlNode blip, PowerPointSlide? slide, ICollection<string>? unsupported = null) {
        if (blip.FirstChild.IsNone) return new OfficePictureColorEffects();
        OfficeXmlNode colors = slide == null ? default : GetSlideColorScheme(slide), map = GetSlideColorMap(slide);
        return PowerPointPictureColorEffectsReader.Read(blip, node => OfficeXmlThemeColors.ResolveColor(node, colors, colorMap: map), unsupported);
    }

    private static void ReportPictureRecolor(string effect, PowerPointShape shape, PowerPointShapePaintContext context) =>
        AddUnsupportedShapeDiagnostic(context.Diagnostics, shape, "Rendered a PowerPoint picture in its own colors, without its '" + effect + "' recoloring.",
            OfficeConversionLossKind.Approximation);

    /// <summary>
    /// A picture or pattern in the tone of a part of a shape, or null when it covers the whole part, where laying the tone over it does the same.
    /// </summary>
    private static OfficeDrawing? ToneTransparentPicture(OfficeDrawing painted, OfficePresetPart part, bool translucent, CancellationToken token) {
        bool unread = false;
        // The tiles of a repeated picture share their bytes.
        var known = new Dictionary<byte[], byte[]?>();
        OfficeDrawing toned = painted.MapColors(part.Tone, bytes => {
            if (!known.TryGetValue(bytes, out byte[]? mapped)) {
                known[bytes] = mapped = OfficePictureColorEffects.Map(bytes, part.Tone, token, out bool transparent);
                translucent |= transparent;
                unread |= mapped == null;
            }
            return mapped;
        });
        return translucent && !unread ? toned : null;
    }
}
