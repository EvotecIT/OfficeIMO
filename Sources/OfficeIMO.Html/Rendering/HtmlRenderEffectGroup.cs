using System.Collections.ObjectModel;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Backend-neutral ordered paint group with one affine transform and isolated opacity.
/// </summary>
public sealed class HtmlRenderEffectGroup : HtmlRenderVisual {
    private readonly ReadOnlyCollection<HtmlRenderVisual> _visuals;

    internal HtmlRenderEffectGroup(
        double x,
        double y,
        double width,
        double height,
        OfficeTransform transform,
        double opacity,
        IEnumerable<HtmlRenderVisual> visuals,
        int paintOrder,
        string? source,
        double? layoutY = null,
        HtmlRenderGroupEffects? effects = null)
        : base(HtmlRenderVisualKind.EffectGroup, x, y, width, height, paintOrder, null, source, layoutY) {
        if (double.IsNaN(opacity) || double.IsInfinity(opacity) || opacity < 0D || opacity > 1D) {
            throw new ArgumentOutOfRangeException(nameof(opacity), "Effect-group opacity must be between zero and one.");
        }
        Transform = transform;
        Opacity = opacity;
        Effects = effects;
        _visuals = new List<HtmlRenderVisual>(visuals ?? throw new ArgumentNullException(nameof(visuals)))
            .OrderBy(item => item.PaintOrder)
            .ToList()
            .AsReadOnly();
    }

    // Children keep their order, so a moved copy does not sort them again.
    private HtmlRenderEffectGroup(HtmlRenderEffectGroup source, double x, double y, double layoutY, OfficeTransform transform,
        HtmlRenderGroupEffects? effects, List<HtmlRenderVisual> orderedVisuals, int paintOrder)
        : base(HtmlRenderVisualKind.EffectGroup, x, y, source.Width, source.Height, paintOrder, null, source.Source, layoutY) {
        Transform = transform;
        Opacity = source.Opacity;
        Effects = effects;
        _visuals = orderedVisuals.AsReadOnly();
    }

    /// <summary>Destination-space affine transform applied to the group.</summary>
    public OfficeTransform Transform { get; }

    /// <summary>Isolated group opacity from zero through one.</summary>
    public double Opacity { get; }

    internal HtmlRenderGroupEffects? Effects { get; }

    /// <summary>
    /// The box that the transform belongs to. CSS divides a box between pages first and then transforms each page's part
    /// in its own box. Null when the transform only moves the box or changes its width.
    /// </summary>
    internal HtmlRenderTransformedBox? TransformedBox { get; private set; }

    internal HtmlRenderEffectGroup WithTransformedBox(HtmlRenderTransformedBox? box) {
        TransformedBox = box;
        return this;
    }

    /// <summary>Whether the group only holds its children together and paints them unchanged.</summary>
    internal bool IsPlain => Opacity >= 1D && Transform == OfficeTransform.Identity && Effects?.CompositesAsGroup != true;

    /// <summary>Ordered child visuals.</summary>
    public IReadOnlyList<HtmlRenderVisual> Visuals => _visuals;

    internal override HtmlRenderVisual TranslateCore(double offsetX, double offsetY, int paintOrder) {
        OfficeTransform transform = RebaseTransform(Transform, offsetX, offsetY);
        return new HtmlRenderEffectGroup(
            X + offsetX,
            Y + offsetY,
            Width,
            Height,
            transform,
            Opacity,
            _visuals.Select((visual, index) => visual.Translate(offsetX, offsetY, index)),
            paintOrder,
            Source,
            LayoutY + offsetY,
            Effects?.Translate(offsetX, offsetY)).WithTransformedBox(TransformedBox?.Translate(offsetX, offsetY));
    }

    internal override HtmlRenderVisual TranslateThrough(HtmlRenderOffset[] offsets, int paintOrder) {
        double x = X, y = Y, layoutY = LayoutY;
        OfficeTransform transform = Transform;
        HtmlRenderGroupEffects? effects = Effects;
        HtmlRenderTransformedBox? box = TransformedBox;
        foreach (HtmlRenderOffset offset in offsets) {
            x += offset.X;
            y += offset.Y;
            if (!offset.PaintOnly) layoutY += offset.Y;
            transform = RebaseTransform(transform, offset.X, offset.Y);
            effects = effects?.Translate(offset.X, offset.Y);
            box = box?.Translate(offset.X, offset.Y);
        }
        var visuals = new List<HtmlRenderVisual>(_visuals.Count);
        for (int index = 0; index < _visuals.Count; index++) visuals.Add(_visuals[index].TranslateThrough(offsets, index));
        return CopyStackingContextTo(new HtmlRenderEffectGroup(this, x, y, layoutY, transform, effects, visuals, paintOrder).WithTransformedBox(box));
    }

    internal override HtmlRenderVisual TranslatePaintCore(double offsetX, double offsetY, int paintOrder) {
        OfficeTransform transform = RebaseTransform(Transform, offsetX, offsetY);
        return new HtmlRenderEffectGroup(
            X + offsetX,
            Y + offsetY,
            Width,
            Height,
            transform,
            Opacity,
            _visuals.Select((visual, index) => visual.TranslatePaint(offsetX, offsetY, index)),
            paintOrder,
            Source,
            LayoutY,
            Effects?.Translate(offsetX, offsetY)).WithTransformedBox(TransformedBox?.Translate(offsetX, offsetY));
    }

    internal HtmlRenderVisual ProjectPaint(IEnumerable<HtmlRenderVisual> visuals, double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderEffectGroup(
            X + offsetX, Y + offsetY, Width, Height,
            RebaseTransform(Transform, offsetX, offsetY), Opacity, visuals,
            paintOrder, Source, LayoutY, Effects?.Translate(offsetX, offsetY)).WithTransformedBox(TransformedBox?.Translate(offsetX, offsetY));

    private static OfficeTransform RebaseTransform(OfficeTransform transform, double offsetX, double offsetY) =>
        OfficeTransform.Translate(-offsetX, -offsetY)
            .Then(transform)
            .Then(OfficeTransform.Translate(offsetX, offsetY));
}
