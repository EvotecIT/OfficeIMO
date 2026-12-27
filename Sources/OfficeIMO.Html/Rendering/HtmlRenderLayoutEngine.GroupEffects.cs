using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Whether paint so far contains a blended group, so enclosing stacking contexts have to isolate it.</summary>
    private readonly System.Runtime.CompilerServices.ConditionalWeakTable<IElement, object> _planeIds = new();
    private bool _usesBlendModes;
    /// <summary>Whether finished pages contain filters or 3D planes that still have to become ordinary paint.</summary>
    private bool _projectsEffects;

    /// <summary>Gets the group effects of a box besides its opacity and 2D transform; null without any. A generated box has no element; its parent is the element whose 3D space it joins.</summary>
    private HtmlRenderGroupEffects? ResolveGroupEffects(IElement? element, IElement? parent, HtmlRenderBoxStyle style,
        HtmlMatrix3D? transform, double x, double y, double width, double height, string source) {
        HtmlRenderBoxEffects? box = style.BoxEffects;
        if (box == null && transform == null) return null;
        IReadOnlyList<HtmlRenderVisual>? mask = box?.MaskLayers.Count > 0 ? CreateMask(box.MaskLayers, style, x, y, width, height, source) : null;
        HtmlRenderGroup3D? plane = ResolvePlane(element, parent, style, box, transform, x, y, width, height);
        if (plane != null) _projectsEffects = true;
        if (box != null && box.BlendMode != OfficeBlendMode.Normal) _usesBlendModes = true;
        var effects = new HtmlRenderGroupEffects {
            BlendMode = box?.BlendMode ?? OfficeBlendMode.Normal,
            Isolated = box?.Isolate == true,
            Mask = mask,
            ThreeD = plane
        };
        return effects.CompositesAsGroup || plane != null ? effects : null;
    }

    private HtmlRenderGroup3D? ResolvePlane(IElement? element, IElement? parent, HtmlRenderBoxStyle style, HtmlRenderBoxEffects? box,
        HtmlMatrix3D? transform, double x, double y, double width, double height) {
        HtmlMatrix3D? perspective = null;
        if (style.TransformAppliesToBox && box?.Perspective is { } distance
            && !HtmlCssTransformParser.TryCreatePerspective(distance, box.PerspectiveOrigin, x, y, width, height, TransformLengths(style), out perspective)) perspective = null;
        // Effects that paint a box as one group flatten its children into its plane.
        bool preserve = style.TransformAppliesToBox && box is { Preserve3D: true, GroupsPaint: false } && style.OverflowX == "visible" && style.OverflowY == "visible"
            && style.ClipPath == "none" && style.Clip == "auto" && !(style.OpacityWasSpecified && style.Opacity < 1D);
        bool joinsParent = parent != null && _layoutStyles.TryGetValue(parent, out HtmlRenderBoxStyle? parentStyle)
            && (parentStyle.BoxEffects?.Preserve3D == true || transform != null && parentStyle.BoxEffects?.Perspective != null);
        bool hidden = box?.BackfaceHidden == true && (transform != null || joinsParent);
        // An unprojected 3D transform is an ordinary 2D transform of the box.
        if (perspective == null && !preserve && !hidden && !joinsParent && (transform == null || transform.TryGetAffine(out _))) return null;
        return new HtmlRenderGroup3D(element == null ? new object() : _planeIds.GetOrCreateValue(element),
            parent == null ? null : _planeIds.GetOrCreateValue(parent)) {
            Transform = transform,
            Perspective = perspective,
            Preserve3D = preserve,
            BackfaceHidden = hidden
        };
    }

    private HtmlCssTransformLengths TransformLengths(HtmlRenderBoxStyle style) => new(style.Font.Size, _styleResolver.RootFontSize, CssViewportWidth, CssViewportHeight,
        style.ContainerUnitWidth ?? double.NaN, style.ContainerUnitHeight ?? double.NaN, style.CharacterAdvance);

    /// <summary>Puts the box's filters around its finished paint, below its clip, mask and opacity.</summary>
    private IReadOnlyList<HtmlRenderVisual> AddFilterGroup(IReadOnlyList<HtmlRenderVisual> visuals, HtmlRenderBoxStyle style,
        double x, double y, double width, double height, string source) {
        if (style.BoxEffects is not { Filters.Count: > 0 } box || visuals.Count == 0) return visuals;
        _projectsEffects = true;
        return new[] {
            new HtmlRenderEffectGroup(x, y, Math.Max(0.01D, width), Math.Max(0.01D, height), OfficeTransform.Identity, 1D, visuals, 0, source,
                effects: new HtmlRenderGroupEffects { Filters = box.Filters })
        };
    }

    /// <summary>Keeps blend modes inside a stacking context from reaching the paint behind it.</summary>
    private IReadOnlyList<HtmlRenderVisual> IsolateBlending(IReadOnlyList<HtmlRenderVisual> visuals, string source) {
        if (!_usesBlendModes || !ContainsExposedBlending(visuals)) return visuals;
        var bounds = ResolveSemanticBounds(visuals, 0.01D, 0.01D);
        return new[] {
            new HtmlRenderEffectGroup(bounds.X, bounds.Y, bounds.Width, bounds.Height, OfficeTransform.Identity, 1D, visuals, 0, source,
                effects: new HtmlRenderGroupEffects { Isolated = true })
        };
    }

    private static bool ContainsExposedBlending(IReadOnlyList<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderEffectGroup { Effects: { } effects }) {
                if (effects.BlendMode != OfficeBlendMode.Normal) return true;
                if (effects.CompositesAsGroup) continue;
            }
            if (GetGroupChildren(visual) is { } children && ContainsExposedBlending(children)) return true;
        }
        return false;
    }

    /// <summary>Builds paint whose luminosity is the coverage of the mask layers.</summary>
    private IReadOnlyList<HtmlRenderVisual> CreateMask(IReadOnlyList<HtmlRenderMaskLayer> layers, HtmlRenderBoxStyle style,
        double x, double y, double width, double height, string source) {
        string maskSource = source + ":mask";
        var mask = new List<HtmlRenderVisual>();
        for (int index = layers.Count - 1; index >= 0; index--) {
            HtmlRenderMaskLayer layer = layers[index];
            if (layer.Undrawn != null) ReportUndrawnEffect("A CSS mask layer was not drawn as authored.", source, layer.Undrawn.Substring(0, Math.Min(layer.Undrawn.Length, 256)));
            IReadOnlyList<HtmlRenderVisual> coverage = CreateMaskLayer(layer, style, x, y, width, height, maskSource);
            if (mask.Count == 0) {
                mask.AddRange(coverage);
                continue;
            }
            // Layers combine with everything below them. In gray, these blend modes are the coverage formulas.
            OfficeBlendMode mode = layer.Composite switch {
                "intersect" => OfficeBlendMode.Multiply,
                "exclude" => OfficeBlendMode.Exclusion,
                "subtract" => OfficeBlendMode.Multiply,
                _ => OfficeBlendMode.Screen
            };
            if (layer.Composite == "subtract") mask.Add(MaskGroup(new[] { MaskRectangle(OfficeColor.White) }, OfficeBlendMode.Difference));
            mask.Add(MaskGroup(coverage, mode));
        }
        return mask.Select((visual, index) => visual.WithPaintOrder(index, owned: true)).ToArray();

        HtmlRenderShape MaskRectangle(OfficeColor color) {
            OfficeShape shape = OfficeShape.Rectangle(Math.Max(0.01D, width), Math.Max(0.01D, height));
            shape.FillColor = color;
            shape.StrokeColor = null;
            shape.StrokeWidth = 0D;
            return new HtmlRenderShape(shape, x, y, 0, source: maskSource);
        }

        HtmlRenderEffectGroup MaskGroup(IReadOnlyList<HtmlRenderVisual> visuals, OfficeBlendMode mode) => new(x, y, Math.Max(0.01D, width), Math.Max(0.01D, height),
            OfficeTransform.Identity, 1D, visuals, 0, maskSource, effects: new HtmlRenderGroupEffects { BlendMode = mode });

        IReadOnlyList<HtmlRenderVisual> CreateMaskLayer(HtmlRenderMaskLayer layer, HtmlRenderBoxStyle boxStyle,
            double boxX, double boxY, double boxWidth, double boxHeight, string layerSource) {
            var paint = new List<HtmlRenderVisual> { MaskRectangle(OfficeColor.Black) };
            if (layer.Image == null) return paint;
            HtmlRenderBoxStyle maskStyle = boxStyle.Clone();
            maskStyle.BackgroundImageLayers = new[] { layer.Image };
            maskStyle.BackgroundImageLayerCount = 1;
            var image = new List<HtmlRenderVisual>();
            AddBackgroundImageLayer(image, maskStyle, layer.Image, 0, boxX, boxY, boxWidth, boxHeight, boxStyle.BorderInsets, default, source, source, layerSource);
            if (layer.Luminance) {
                // PDF weighs the channels of a mask differently from CSS; both agree on grays.
                static OfficeColor Luminance(OfficeColor color) {
                    byte value = (byte)Math.Round(0.2126D * color.R + 0.7152D * color.G + 0.0722D * color.B);
                    return OfficeColor.FromRgba(value, value, value, color.A);
                }
                paint.AddRange(new HtmlRenderColorMap(Luminance, bytes => MapImagePixels(bytes, Luminance, layerSource)).Apply(image));
            } else {
                // Shapes of one gradient never overlap, so their alpha becomes an opaque gray. A drawing may stack
                // translucent paint and keeps its alpha in white instead.
                static OfficeColor Gray(OfficeColor color) => OfficeColor.FromRgb(color.A, color.A, color.A);
                static OfficeColor White(OfficeColor color) => OfficeColor.FromRgba(255, 255, 255, color.A);
                var gray = new HtmlRenderColorMap(Gray, bytes => MapImagePixels(bytes, Gray, layerSource));
                var white = new HtmlRenderColorMap(White, bytes => MapImagePixels(bytes, White, layerSource));
                foreach (HtmlRenderVisual visual in image) paint.AddRange((ContainsDrawing(visual) ? white : gray).Apply(new[] { visual }));
            }
            return paint.Select((visual, order) => visual.Translate(0D, 0D, order)).ToArray();
        }
    }

    private static bool ContainsDrawing(HtmlRenderVisual visual) =>
        visual is HtmlRenderDrawing || GetGroupChildren(visual) is { } children && children.Any(ContainsDrawing);

    /// <summary>Paints the background of a box whose image layers blend with the layers below them.</summary>
    private void AddBlendedBackground(ICollection<HtmlRenderVisual> visuals, IReadOnlyList<HtmlRenderVisual> color,
        IReadOnlyList<(IReadOnlyList<HtmlRenderVisual> Paint, OfficeBlendMode Mode)> layers, double x, double y, double width, double height, string source) {
        var paint = new List<HtmlRenderVisual>(color);
        foreach ((IReadOnlyList<HtmlRenderVisual> layer, OfficeBlendMode mode) in layers) {
            if (layer.Count == 0) continue;
            if (mode == OfficeBlendMode.Normal) paint.AddRange(layer);
            else paint.Add(new HtmlRenderEffectGroup(x, y, width, height, OfficeTransform.Identity, 1D, layer, 0, source,
                effects: new HtmlRenderGroupEffects { BlendMode = mode }));
        }
        if (paint.Count == 0) return;
        visuals.Add(new HtmlRenderEffectGroup(x, y, width, height, OfficeTransform.Identity, 1D,
            paint.Select((visual, index) => visual.Translate(0D, 0D, index)).ToArray(), visuals.Count, source,
            effects: new HtmlRenderGroupEffects { Isolated = true }));
    }
}
