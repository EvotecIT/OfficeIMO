using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads the chart fills other than one color or a linear gradient: preset patterns, path gradients and pictures.</summary>
internal static class OfficeOpenXmlChartFills {
    private const int MaximumPictureBytes = 64 * 1024 * 1024;

    /// <summary>Whether a fill of a shape is one that <see cref="Read"/> returns.</summary>
    internal static bool IsSupported(OfficeXmlNode fill, OfficeXmlNode scheme) => fill.LocalName switch {
        "pattFill" => ReadPattern(fill, scheme) != null,
        "gradFill" => ReadPath(fill, scheme) != null,
        "blipFill" => ReadPicture(fill) != null,
        _ => false
    };

    /// <summary>The pattern, path gradient or picture that shape properties hold, or null when they have none or it cannot be drawn.</summary>
    internal static OfficeChartFill? Read(OfficeXmlNode properties, OfficeXmlNode scheme, OfficeXmlNode colorMap = default) {
        foreach (OfficeXmlNode child in properties.Children()) {
            if (child.IsDrawing("pattFill")) return ReadPattern(child, scheme, colorMap);
            if (child.IsDrawing("gradFill")) return ReadPath(child, scheme, colorMap);
            if (child.IsDrawing("blipFill")) return ReadPicture(child);
        }
        return null;
    }

    // How Office spreads these fills over the faces of a solid is not known.
    private static bool IsThreeDimensional(OfficeXmlNode fill) {
        OfficeXmlNode owner = fill.Parent.Parent;
        if (owner.IsChart("marker")) owner = owner.Parent;
        if (owner.IsChart("dPt")) owner = owner.Parent;
        return owner.IsChart("ser") && owner.Parent.LocalName.EndsWith("3DChart", StringComparison.Ordinal);
    }

    /// <summary>The gradient, pattern or picture of the chart or plot area, or null when it cannot be drawn.</summary>
    internal static OfficeChartPointStyle? ReadSurface(OfficeXmlNode properties, OfficeXmlNode scheme, OfficeXmlNode colorMap = default) {
        // Office draws rectangles around a focus in a corner differently on these areas.
        if (Read(properties, scheme, colorMap) is { } fill)
            return fill is OfficeChartPathFill { Path: not OfficeChartGradientPath.Circle } path && (path.Focus.Left != path.Focus.Right || path.Focus.Top != path.Focus.Bottom) ? null : OfficeChartPointStyle.CreateFilled(fill);
        return properties.Child(NsA, "gradFill") is { IsNone: false } gradient && !gradient.Child(NsA, "path").Exists &&
            OfficeOpenXmlChartPointStyles.IsSupportedGradient(gradient, scheme) && OfficeOpenXmlChartPointStyles.ReadGradient(gradient, scheme, colorMap) is { } linear
            ? OfficeChartPointStyle.CreateGradient(linear.Stops, linear.Degrees, null, null, null, null, OfficeOpenXmlChartPointStyles.IsScaled(gradient)) : null;
    }

    private static OfficeChartPatternFill? ReadPattern(OfficeXmlNode pattern, OfficeXmlNode scheme, OfficeXmlNode colorMap = default) =>
        OfficePresetPatterns.FromToken(pattern.Attribute("prst")) is { } preset && Resolve(pattern.Child(NsA, "fgClr"), scheme, colorMap) is { } foreground &&
        Resolve(pattern.Child(NsA, "bgClr"), scheme, colorMap) is { } background ? new OfficeChartPatternFill(preset, foreground, background) : null;

    private static OfficeColor? Resolve(OfficeXmlNode color, OfficeXmlNode scheme, OfficeXmlNode colorMap) =>
        OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms(color) ? null : OfficeOpenXmlThemeColorResolver.ResolveColor(color, scheme, colorMap: colorMap);

    private static OfficeChartPathFill? ReadPath(OfficeXmlNode gradient, OfficeXmlNode scheme, OfficeXmlNode colorMap = default) {
        OfficeXmlNode path = gradient.Child(NsA, "path");
        if (path.IsNone || IsThreeDimensional(gradient) || gradient.Attribute("flip") is not (null or "none") ||
            gradient.Child(NsA, "gsLst").Children().ToList().Any(OfficeOpenXmlThemeColorResolver.HasUnsupportedTransforms) ||
            OfficeOpenXmlChartPointStyles.ReadStops(gradient, scheme, colorMap) is not { } stops) return null;
        OfficeChartGradientPath? kind = path.Attribute("path") switch {
            "circle" => OfficeChartGradientPath.Circle,
            "rect" => OfficeChartGradientPath.Rectangle,
            "shape" => OfficeChartGradientPath.Shape,
            _ => null
        };
        if (kind == null || ReadInsets(path.Child(NsA, "fillToRect")) is not { } focus || ReadInsets(gradient.Child(NsA, "tileRect")) is not { } tile) return null;
        // The focus lies in the shape. The box is the shape, or twice as large around a focus in a corner, as Office stores it.
        if (new[] { focus.Left, focus.Top, focus.Right, focus.Bottom }.Any(inset => inset is < 0D or > 1D) || focus.Left + focus.Right > 1D || focus.Top + focus.Bottom > 1D ||
            tile != default && !(IsBox(tile.Left, tile.Right, focus.Left, focus.Right) && IsBox(tile.Top, tile.Bottom, focus.Top, focus.Bottom))) return null;
        return new OfficeChartPathFill(kind.Value, focus, tile, stops);

        static bool IsBox(double before, double after, double focusBefore, double focusAfter) =>
            before == 0D && after == 0D || before == -1D && after == 0D && focusAfter == 1D || before == 0D && after == -1D && focusBefore == 1D;
    }

    private static OfficeChartInsets? ReadInsets(OfficeXmlNode rectangle) {
        return Read("l") is { } left && Read("t") is { } top && Read("r") is { } right && Read("b") is { } bottom ? new OfficeChartInsets(left, top, right, bottom) : null;

        double? Read(string name) => rectangle.Attribute(name) == null ? 0D : rectangle.IntAttr(name) is int inset ? inset / 100000D : null;
    }

    private static OfficeChartPictureFill? ReadPicture(OfficeXmlNode fill) {
        OfficeXmlNode blip = fill.Child(NsA, "blip"), tile = fill.Child(NsA, "tile");
        // Cropped, inset, mirrored and recolored pictures are not drawn.
        if (IsThreeDimensional(fill) || ReadInsets(fill.Child(NsA, "srcRect")) != default(OfficeChartInsets) ||
            ReadInsets(fill.Child(NsA, "stretch").Child(NsA, "fillRect")) != default(OfficeChartInsets) ||
            tile.Attribute("flip") is not (null or "none") ||
            blip.Children().ToList().Any(child => !child.IsDrawing("alphaModFix") && !child.IsDrawing("extLst")) || LoadPicture(blip) is not { } picture) return null;
        double opacity = blip.Child(NsA, "alphaModFix") is { IsNone: false } alpha && alpha.Attribute("amt") != null
            ? alpha.IntAttr("amt") is int amount and >= 0 and <= 100000 ? amount / 100000D : double.NaN : 1D;
        if (double.IsNaN(opacity)) return null;
        OfficeXmlNode options = fill.Parent.Parent.Child(NsC, "pictureOptions");
        OfficeChartPictureLayout layout = options.ChildVal(NsC, "pictureFormat") switch {
            "stack" => OfficeChartPictureLayout.Stack,
            "stackScale" => OfficeChartPictureLayout.StackUnits,
            _ => tile.IsNone ? OfficeChartPictureLayout.Stretch : OfficeChartPictureLayout.Tile
        };
        double unit = options.Child(NsC, "pictureStackUnit").DoubleVal() ?? 1D;
        if (!(unit > 0D) || double.IsInfinity(unit)) return null;
        if (layout != OfficeChartPictureLayout.Tile) return new OfficeChartPictureFill(picture, layout) { Opacity = opacity, StackUnit = unit };
        double scaleX = (tile.IntAttr("sx") ?? 100000) / 100000D, scaleY = (tile.IntAttr("sy") ?? 100000) / 100000D;
        string? align = tile.Attribute("algn");
        if (!(scaleX > 0D) || !(scaleY > 0D)) return null;
        return new OfficeChartPictureFill(picture, layout) {
            Opacity = opacity, ScaleX = scaleX, ScaleY = scaleY, OffsetX = (tile.IntAttr("tx") ?? 0) / 12700D, OffsetY = (tile.IntAttr("ty") ?? 0) / 12700D,
            AlignX = align switch { "t" or "ctr" or "b" => 0.5D, "tr" or "r" or "br" => 1D, _ => 0D },
            AlignY = align switch { "l" or "ctr" or "r" => 0.5D, "bl" or "b" or "br" => 1D, _ => 0D }
        };
    }

    private static OfficeChartPicture? LoadPicture(OfficeXmlNode blip) {
        if (blip.Attribute(OfficeXmlNamespaces.Relationships, "embed") is not { Length: > 0 } id || blip.Tree is not { } tree) return null;
        // Points of one chart mostly share their picture, which is loaded once for each time the chart is drawn.
        return OfficeOpenXmlChartFidelityScope.GetPicture(tree, id, () => {
            if (OfficeOpenXmlChartTextReader.ChartPartOfSpace(new OfficeXmlNode(tree, tree.Root)) is not { } part) return null;
            try {
                using Stream? source = part.OpenImage(id);
                if (source == null || ReadBytes(source) is not { } bytes || !OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo info) ||
                    info.Width <= 0 || info.Height <= 0) return null;
                double width = info.Width * 72D / (info.DpiX > 0D ? info.DpiX : 96D), height = info.Height * 72D / (info.DpiY > 0D ? info.DpiY : 96D);
                string contentType = info.ContentType;
                if (info.Format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg)) {
                    if (!OfficeImagePngConverter.TryConvertToPng(bytes, new OfficeRasterDecodeOptions(), out byte[] png, out _)) return null;
                    bytes = png;
                    contentType = "image/png";
                }
                return new OfficeChartPicture(bytes, contentType, width, height);
            } catch (Exception exception) when (exception is IOException or InvalidDataException or InvalidOperationException or NotSupportedException or OfficeLimitExceededException) {
                return null;
            }
        });
    }

    private static byte[]? ReadBytes(Stream source) {
        using var buffer = new MemoryStream();
        var chunk = new byte[81920];
        for (int read; (read = source.Read(chunk, 0, chunk.Length)) > 0;) {
            if (buffer.Length + read > MaximumPictureBytes) return null;
            buffer.Write(chunk, 0, read);
        }
        return buffer.Length == 0 ? null : buffer.ToArray();
    }
}
