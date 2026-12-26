using System.Collections.ObjectModel;

namespace OfficeIMO.Html;

/// <summary>Positioned paint fragments that represent one logical text value for extraction.</summary>
public sealed class HtmlRenderLogicalTextGroup : HtmlRenderVisual {
    private readonly ReadOnlyCollection<HtmlRenderVisual> _visuals;

    internal HtmlRenderLogicalTextGroup(
        string text,
        double x,
        double y,
        double width,
        double height,
        IEnumerable<HtmlRenderVisual> visuals,
        int paintOrder,
        string? source,
        double? layoutY = null,
        double? layoutHeight = null,
        HtmlRenderLogicalTextScope? logicalScope = null,
        bool isFlowAnchor = false)
        : base(HtmlRenderVisualKind.LogicalTextGroup, x, y, width, height, paintOrder, null, source, layoutY, layoutHeight) {
        LogicalScope = logicalScope;
        IsFlowAnchor = isFlowAnchor;
        Text = text ?? throw new ArgumentNullException(nameof(text));
        _visuals = new List<HtmlRenderVisual>(visuals ?? throw new ArgumentNullException(nameof(visuals)))
            .OrderBy(item => item.PaintOrder)
            .ToList()
            .AsReadOnly();
    }

    // Children keep their order, so a moved copy does not sort them again.
    private HtmlRenderLogicalTextGroup(HtmlRenderLogicalTextGroup source, double x, double y, double layoutY,
        List<HtmlRenderVisual> orderedVisuals, int paintOrder)
        : base(HtmlRenderVisualKind.LogicalTextGroup, x, y, source.Width, source.Height, paintOrder, null, source.Source, layoutY, source.LayoutHeight) {
        LogicalScope = source.LogicalScope;
        IsFlowAnchor = source.IsFlowAnchor;
        Text = source.Text;
        ExtractsAtPaintBounds = source.ExtractsAtPaintBounds;
        _visuals = orderedVisuals.AsReadOnly();
    }

    /// <summary>Logical source-order text represented by the positioned child fragments.</summary>
    public string Text { get; }

    /// <summary>Ordered positioned paint fragments.</summary>
    public IReadOnlyList<HtmlRenderVisual> Visuals => _visuals;

    internal HtmlRenderLogicalTextScope? LogicalScope { get; }

    /// <summary>A paint-neutral source point whose ownership must survive page slicing.</summary>
    internal bool IsFlowAnchor { get; }

    /// <summary>
    /// Whether extraction places the logical text over the paint bounds, as for small caps drawn
    /// as capitals, so adjacent replacements keep their spacing and line.
    /// </summary>
    internal bool ExtractsAtPaintBounds { get; init; }

    internal override HtmlRenderVisual TranslateCore(double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderLogicalTextGroup(Text, X + offsetX, Y + offsetY, Width, Height, _visuals.Select((visual, index) => visual.Translate(offsetX, offsetY, index)), paintOrder, Source, LayoutY + offsetY, LayoutHeight, LogicalScope, IsFlowAnchor) { ExtractsAtPaintBounds = ExtractsAtPaintBounds };

    internal override HtmlRenderVisual TranslateThrough(HtmlRenderOffset[] offsets, int paintOrder) {
        double x = X, y = Y, layoutY = LayoutY;
        foreach (HtmlRenderOffset offset in offsets) {
            x += offset.X;
            y += offset.Y;
            if (!offset.PaintOnly) layoutY += offset.Y;
        }
        var visuals = new List<HtmlRenderVisual>(_visuals.Count);
        for (int index = 0; index < _visuals.Count; index++) visuals.Add(_visuals[index].TranslateThrough(offsets, index));
        return CopyStackingContextTo(new HtmlRenderLogicalTextGroup(this, x, y, layoutY, visuals, paintOrder));
    }

    internal override HtmlRenderVisual TranslatePaintCore(double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderLogicalTextGroup(Text, X + offsetX, Y + offsetY, Width, Height, _visuals.Select((visual, index) => visual.TranslatePaint(offsetX, offsetY, index)), paintOrder, Source, LayoutY, LayoutHeight, LogicalScope, IsFlowAnchor) { ExtractsAtPaintBounds = ExtractsAtPaintBounds };

    internal HtmlRenderVisual ProjectPaint(IEnumerable<HtmlRenderVisual> visuals, double offsetX, double offsetY, int paintOrder, bool ownsLogicalText) =>
        new HtmlRenderLogicalTextGroup(ownsLogicalText ? Text : string.Empty,
            X + offsetX, Y + offsetY, Width, Height, visuals, paintOrder, Source, LayoutY, LayoutHeight, LogicalScope, IsFlowAnchor) { ExtractsAtPaintBounds = ExtractsAtPaintBounds };
}

/// <summary>Shared identity of discontiguous paint fragments for one logical text scope.</summary>
internal sealed class HtmlRenderLogicalTextScope {
    internal HtmlRenderLogicalTextScope(bool preserveBlockSeparators = false) => PreserveBlockSeparators = preserveBlockSeparators;
    internal bool PreserveBlockSeparators { get; }
}
