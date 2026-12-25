using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private void ApplyBoxEffects(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        double? ResolveLength(string value) =>
            TryResolveLength(value, 0D, style.Font.Size, _rootFontSize, out double length) ? length : null;

        HtmlCssBlendModeParser.TryParse(computed.GetValue("mix-blend-mode"), out OfficeBlendMode blendMode);
        HtmlCssBlendModeParser.TryParseList(computed.GetValue("background-blend-mode"), out IReadOnlyList<OfficeBlendMode> backgroundBlendModes);
        HtmlCssFilterParser.TryParse(computed.GetValue("filter"), ResolveLength, style.Color, out IReadOnlyList<HtmlCssFilter> filters);
        string perspective = NormalizeCssValue(computed.GetValue("perspective"), "none");
        var effects = new HtmlRenderBoxEffects {
            BlendMode = blendMode,
            Isolate = NormalizeCssValue(computed.GetValue("isolation"), "auto") == "isolate",
            BackgroundBlendModes = backgroundBlendModes.Any(mode => mode != OfficeBlendMode.Normal) ? backgroundBlendModes : Array.Empty<OfficeBlendMode>(),
            MaskLayers = ResolveMaskLayers(computed),
            Filters = filters,
            // Browsers treat a distance below one pixel as one pixel.
            Perspective = perspective == "none" ? null : ResolveLength(perspective) is { } distance ? Math.Max(1D, distance) : null,
            PerspectiveOrigin = NormalizeCssValue(computed.GetValue("perspective-origin"), "50% 50%"),
            Preserve3D = NormalizeCssValue(computed.GetValue("transform-style"), "flat") == "preserve-3d",
            BackfaceHidden = NormalizeCssValue(computed.GetValue("backface-visibility"), "visible") == "hidden"
        };
        style.BoxEffects = effects.GroupsPaint || effects.BackgroundBlendModes.Count > 0 || effects.Perspective.HasValue
            || effects.Preserve3D || effects.BackfaceHidden ? effects : null;

        var curvatures = new double[HtmlComputedStyleEngine.CornerShapeLonghands.Length];
        bool shaped = false;
        for (int index = 0; index < curvatures.Length; index++) {
            if (!HtmlCssCornerShapeParser.TryParse(computed.GetValue(HtmlComputedStyleEngine.CornerShapeLonghands[index]), out curvatures[index]))
                curvatures[index] = HtmlCssCornerShapeParser.Round;
            shaped |= curvatures[index] != HtmlCssCornerShapeParser.Round;
        }
        style.CornerCurvatures = shaped ? curvatures : null;
        style.InitialLetter = HtmlCssInitialLetterParser.TryParse(computed.GetValue("initial-letter"), out HtmlInitialLetter? letter) ? letter : null;
    }

    private IReadOnlyList<HtmlRenderMaskLayer> ResolveMaskLayers(HtmlComputedStyle computed) {
        IReadOnlyList<string> images = HtmlRenderCssValues.SplitTopLevelCommas(computed.GetValue("mask-image"));
        if (images.All(image => image.Trim().Equals("none", StringComparison.OrdinalIgnoreCase))) return Array.Empty<HtmlRenderMaskLayer>();
        IReadOnlyList<string>[] longhands = HtmlComputedStyleEngine.MaskLonghands
            .Select(name => HtmlRenderCssValues.SplitTopLevelCommas(computed.GetValue(name))).ToArray();
        string Longhand(int property, int layer, string fallback) => GetLayerValue(longhands[property], layer, string.Empty, fallback).ToLowerInvariant();

        var layers = new List<HtmlRenderMaskLayer>(images.Count);
        for (int index = 0; index < images.Count && index < _options.MaxBackgroundImageLayers; index++) {
            string box = Longhand(4, index, "border-box"), clip = Longhand(5, index, "border-box");
            HtmlRenderBackgroundLayer? image = TryCreateImageLayer(images[index], Longhand(1, index, "0% 0%"), Longhand(3, index, "repeat"),
                Longhand(2, index, "auto"), ResolveMaskBox(box), ResolveMaskBox(clip));
            // An image that cannot be drawn is transparent black, which hides the box; "none" is the same by definition.
            string? undrawn = image == null && !images[index].Trim().Equals("none", StringComparison.OrdinalIgnoreCase) ? "mask-image=" + images[index].Trim()
                : clip == "text" ? "mask-clip=text"
                : index == _options.MaxBackgroundImageLayers - 1 && images.Count > _options.MaxBackgroundImageLayers ? "mask-image layers=" + images.Count
                : null;
            layers.Add(new HtmlRenderMaskLayer(image, Longhand(6, index, "add"), Longhand(7, index, "match-source") == "luminance", undrawn));
        }
        return layers;
    }

    private static string ResolveMaskBox(string value) => value switch {
        "padding-box" => value,
        "content-box" or "fill-box" => "content-box",
        _ => "border-box"
    };

    private HtmlRenderBackgroundLayer? TryCreateImageLayer(string value, string position, string repeat, string size, string origin, string clip) {
        const string attachment = "scroll";
        IReadOnlyList<string> urls = HtmlResourcePipeline.ExtractCssUrls(value);
        if (urls.Count > 0) return new HtmlRenderBackgroundLayer(urls[0], position, repeat, size, origin, clip, attachment);
        if (HtmlCssLinearGradientParser.TryParse(value, _options.MaxGradientStops, out HtmlCssLinearGradientDefinition? linear, out _) && linear != null)
            return new HtmlRenderBackgroundLayer(linear, position, repeat, size, origin, clip, attachment);
        if (HtmlCssRadialGradientParser.TryParse(value, _options.MaxGradientStops, out HtmlCssRadialGradientDefinition? radial, out _) && radial != null)
            return new HtmlRenderBackgroundLayer(radial, position, repeat, size, origin, clip, attachment);
        return HtmlCssConicGradientParser.TryParse(value, _options.MaxGradientStops, out HtmlCssConicGradientDefinition? conic, out _) && conic != null
            ? new HtmlRenderBackgroundLayer(conic, position, repeat, size, origin, clip, attachment)
            : null;
    }

    private void ApplyTextPaint(HtmlComputedStyle computed, HtmlRenderBoxStyle style, HtmlRenderBoxStyle? parent) {
        HtmlRenderTextPaint? inherited = parent?.TextPaint;
        OfficeColor? Color(string property) => HtmlRenderCssValues.TryColor(computed.GetValue(property), out OfficeColor color) ? color : null;

        OfficeColor? fill = Color("-webkit-text-fill-color");
        // Clipped background text already replaced its transparent fill with the colour of the background.
        if (fill is { A: 0 } && style.TextPaint?.Fill is { } clipped) fill = clipped;
        else if (fill is { A: 0 } && inherited?.Fill is { A: > 0 } inheritedFill && computed.IsInheritedValue("-webkit-text-fill-color")) fill = inheritedFill;
        string order = computed.GetValue("paint-order").Trim().ToLowerInvariant();
        string position = computed.GetValue("text-emphasis-position").Trim().ToLowerInvariant();
        bool vertical = style.WritingMode is "vertical-rl" or "vertical-lr";
        HtmlCssTextEmphasisParser.TryParseStyle(NormalizeCssValue(computed.GetValue("text-emphasis-style"), "none"), vertical, out HtmlTextEmphasisMark? emphasis);
        var paint = new HtmlRenderTextPaint {
            Fill = fill,
            StrokeWidth = inherited != null && computed.IsInheritedValue("-webkit-text-stroke-width")
                ? inherited.StrokeWidth : ResolveTextStrokeWidth(computed.GetValue("-webkit-text-stroke-width"), style.Font.Size),
            StrokeColor = Color("-webkit-text-stroke-color"),
            StrokeFirst = PaintsStrokeBeforeFill(order),
            Emphasis = emphasis,
            EmphasisColor = Color("text-emphasis-color"),
            EmphasisUnder = position.IndexOf("under", StringComparison.Ordinal) >= 0,
            EmphasisLeft = position.IndexOf("left", StringComparison.Ordinal) >= 0
        };
        if (paint == inherited) style.TextPaint = inherited;
        else style.TextPaint = paint.Fill.HasValue || paint.HasStroke || paint.Emphasis != null ? paint : null;
    }

    // Layers left out of the list follow it in the order fill, stroke, markers.
    private static bool PaintsStrokeBeforeFill(string order) {
        int fill = order.IndexOf("fill", StringComparison.Ordinal), stroke = order.IndexOf("stroke", StringComparison.Ordinal);
        return stroke >= 0 && (fill < 0 || stroke < fill);
    }

    private double ResolveTextStrokeWidth(string value, double fontSize) {
        string normalized = value.Trim().ToLowerInvariant();
        return normalized switch {
            "" => 0D,
            "thin" => 1D,
            "medium" => 3D,
            "thick" => 5D,
            _ => TryResolveLength(normalized, 0D, fontSize, _rootFontSize, out double width) ? Math.Max(0D, width) : 0D
        };
    }
}
