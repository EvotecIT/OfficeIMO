using AngleSharp.Dom;
using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddOuterBoxShadows(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        IElement source,
        string sourceDescription) {
        if (!ValidateBoxShadows(style, source, sourceDescription)) return;

        for (int index = style.BoxShadows.Count - 1; index >= 0; index--) {
            HtmlCssBoxShadow layer = style.BoxShadows[index];
            OfficeShadow shadow = layer.Shadow;
            if (layer.Inset || shadow.Opacity <= 0D) continue;

            double shadowWidth = width + layer.SpreadRadius * 2D;
            double shadowHeight = height + layer.SpreadRadius * 2D;
            if (shadowWidth <= 0.0001D || shadowHeight <= 0.0001D) continue;
            HtmlResolvedBorderRadii shadowRadii = radii.ExpandShadow(layer.SpreadRadius, shadowWidth, shadowHeight);
            OfficeShape carrier = CreateBoxShape(shadowWidth, shadowHeight, shadowRadii);
            carrier.FillColor = null;
            carrier.StrokeColor = null;
            carrier.StrokeWidth = 0D;
            carrier.Shadow = shadow.Clone();
            string layerSource = BoxShadowSource(sourceDescription, index, style.BoxShadowLayerCount, inset: false);
            if (style.BackgroundColor?.A == 255 && style.BackgroundColorClip != "border-area") {
                visuals.Add(new HtmlRenderShape(carrier, x - layer.SpreadRadius, y - layer.SpreadRadius, visuals.Count, source: layerSource));
                continue;
            }
            // An outer shadow is never drawn inside the border box, which only an opaque background hides.
            double reach = Math.Abs(layer.SpreadRadius) + shadow.BlurRadius * 3D + Math.Max(Math.Abs(shadow.OffsetX), Math.Abs(shadow.OffsetY)) + 1D;
            double clipX = x - reach;
            double clipY = y - reach;
            var shadowPaint = new HtmlRenderShape(carrier, x - layer.SpreadRadius, y - layer.SpreadRadius, 0, source: layerSource);
            visuals.Add(new HtmlRenderPathClipGroup(
                clipX,
                clipY,
                CreateOutsideBoxClipPath(width, height, reach, radii),
                new HtmlRenderVisual[] { shadowPaint },
                visuals.Count,
                source: layerSource));
        }
    }

    /// <summary>Even-odd clip covering a margin of <paramref name="reach"/> around a box, leaving the box itself out.</summary>
    private static OfficeClipPath CreateOutsideBoxClipPath(double width, double height, double reach, HtmlResolvedBorderRadii radii) {
        double outerWidth = width + reach * 2D;
        double outerHeight = height + reach * 2D;
        var commands = new List<OfficePathCommand> {
            OfficePathCommand.MoveTo(0D, 0D),
            OfficePathCommand.LineTo(outerWidth, 0D),
            OfficePathCommand.LineTo(outerWidth, outerHeight),
            OfficePathCommand.LineTo(0D, outerHeight),
            OfficePathCommand.Close()
        };
        foreach (OfficePathCommand command in radii.CreatePathCommands(width, height)) {
            commands.Add(command.Translate(-reach, -reach));
        }
        return OfficeClipPath.Path(outerWidth, outerHeight, commands, OfficeFillRule.EvenOdd);
    }

    private void AddInsetBoxShadows(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBorderInsets borderInsets,
        HtmlResolvedBorderRadii radii,
        IElement source,
        string sourceDescription) {
        if (width - borderInsets.Horizontal <= 0.0001D
            || height - borderInsets.Vertical <= 0.0001D) return;
        if (!ValidateBoxShadows(style, source, sourceDescription)) return;

        BackgroundPaintBox paddingBox = ResolveBackgroundBox(
            "padding-box", x, y, width, height, borderInsets, style, radii);

        for (int index = style.BoxShadows.Count - 1; index >= 0; index--) {
            HtmlCssBoxShadow layer = style.BoxShadows[index];
            if (!layer.Inset || layer.Shadow.Opacity <= 0D) continue;
            IReadOnlyList<HtmlRenderVisual> layers = CreateInsetShadowLayers(
                layer,
                paddingBox.X,
                paddingBox.Y,
                paddingBox.Width,
                paddingBox.Height,
                paddingBox.Radii,
                BoxShadowSource(sourceDescription, index, style.BoxShadowLayerCount, inset: true));
            if (layers.Count == 0) continue;

            HtmlResolvedBorderRadii normalized = paddingBox.Radii;
            if (normalized.IsZero) {
                visuals.Add(new HtmlRenderClipGroup(
                    paddingBox.X,
                    paddingBox.Y,
                    paddingBox.Width,
                    paddingBox.Height,
                    clipHorizontal: true,
                    clipVertical: true,
                    layers,
                    visuals.Count,
                    source: BoxShadowSource(sourceDescription, index, style.BoxShadowLayerCount, inset: true)));
            } else {
                visuals.Add(new HtmlRenderPathClipGroup(
                    paddingBox.X,
                    paddingBox.Y,
                    CreateBoxClipPath(paddingBox.Width, paddingBox.Height, normalized),
                    layers,
                    visuals.Count,
                    source: BoxShadowSource(sourceDescription, index, style.BoxShadowLayerCount, inset: true)));
            }
        }
    }

    private bool ValidateBoxShadows(HtmlRenderBoxStyle style, IElement source, string sourceDescription) {
        if (style.UnsupportedBoxShadow.Length > 0) {
            if (_reportedBoxShadowFallbacks.Add(sourceDescription)) {
                _diagnostics.Add(
                    ComponentName,
                    HtmlRenderDiagnosticCodes.BoxShadowValueUnsupported,
                    "A CSS box shadow was omitted.",
                    OfficeDiagnosticSeverity.Warning,
                    HtmlRenderStyleResolver.DescribeSource(source),
                    "box-shadow=" + style.UnsupportedBoxShadow,
                    OfficeConversionLossKind.Omission);
            }
            return false;
        }

        if (style.BoxShadowLayerCount > _options.MaxBoxShadowLayers
            && _reportedBoxShadowFallbacks.Add(sourceDescription + ":limit")) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.BoxShadowLayerLimit,
                "CSS box-shadow layers beyond the configured per-element limit were omitted.",
                OfficeDiagnosticSeverity.Warning,
                HtmlRenderStyleResolver.DescribeSource(source),
                "layers=" + style.BoxShadowLayerCount.ToString(CultureInfo.InvariantCulture)
                    + ";limit=" + _options.MaxBoxShadowLayers.ToString(CultureInfo.InvariantCulture),
                OfficeConversionLossKind.Omission);
        }
        return style.BoxShadows.Count > 0;
    }

    private static IReadOnlyList<HtmlRenderVisual> CreateInsetShadowLayers(
        HtmlCssBoxShadow layer,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        string source) {
        var visuals = new List<HtmlRenderVisual>();
        OfficeShadow shadow = layer.Shadow;
        if (shadow.BlurRadius > 0D) {
            const int blurLayers = 4;
            for (int index = blurLayers; index >= 1; index--) {
                double factor = index / (double)blurLayers;
                double opacity = shadow.Opacity * (0.04D + (blurLayers - index + 1) * 0.05D);
                AddInsetShadowRing(
                    visuals,
                    x,
                    y,
                    width,
                    height,
                    radii,
                    shadow,
                    layer.SpreadRadius + shadow.BlurRadius * factor,
                    opacity,
                    source + ":blur");
            }
        }
        AddInsetShadowRing(visuals, x, y, width, height, radii, shadow, layer.SpreadRadius, shadow.Opacity, source);
        return visuals;
    }

    private static void AddInsetShadowRing(
        ICollection<HtmlRenderVisual> visuals,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        OfficeShadow shadow,
        double inset,
        double opacity,
        string source) {
        if (opacity <= 0D) return;
        double innerX = inset + shadow.OffsetX;
        double innerY = inset + shadow.OffsetY;
        double innerWidth = width - inset * 2D;
        double innerHeight = height - inset * 2D;

        var commands = new List<OfficePathCommand>();
        AppendRoundedContour(commands, 0D, 0D, width, height, radii.Normalize(width, height));
        if (innerWidth > 0.0001D && innerHeight > 0.0001D) {
            HtmlResolvedBorderRadii innerRadii = inset < 0D
                ? radii.ExpandShadow(-inset, innerWidth, innerHeight)
                : radii.Inset(inset, inset, inset, inset, innerWidth, innerHeight);
            AppendRoundedContour(commands, innerX, innerY, innerWidth, innerHeight, innerRadii);
        }

        double minX = Math.Min(0D, innerX);
        double minY = Math.Min(0D, innerY);
        OfficeShape ring = OfficeShape.Path(commands);
        ring.FillColor = shadow.Color;
        ring.FillOpacity = opacity;
        ring.StrokeWidth = 0D;
        ring.FillRule = OfficeFillRule.EvenOdd;
        visuals.Add(new HtmlRenderShape(ring, x + minX, y + minY, visuals.Count, source: source));
    }

    private static void AppendRoundedContour(
        ICollection<OfficePathCommand> commands,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii) {
        foreach (OfficePathCommand command in radii.CreatePathCommands(width, height)) {
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo:
                    commands.Add(OfficePathCommand.MoveTo(x + command.Point.X, y + command.Point.Y));
                    break;
                case OfficePathCommandKind.LineTo:
                    commands.Add(OfficePathCommand.LineTo(x + command.Point.X, y + command.Point.Y));
                    break;
                case OfficePathCommandKind.CubicBezierTo:
                    commands.Add(OfficePathCommand.CubicBezierTo(
                        x + command.ControlPoint1.X,
                        y + command.ControlPoint1.Y,
                        x + command.ControlPoint2.X,
                        y + command.ControlPoint2.Y,
                        x + command.Point.X,
                        y + command.Point.Y));
                    break;
                case OfficePathCommandKind.Close:
                    commands.Add(OfficePathCommand.Close());
                    break;
            }
        }
    }

    private static string BoxShadowSource(string source, int index, int count, bool inset) {
        if (count == 1 && !inset) return source + ":box-shadow";
        return source + ":box-shadow[" + index.ToString(CultureInfo.InvariantCulture) + "]" + (inset ? ":inset" : string.Empty);
    }
}
