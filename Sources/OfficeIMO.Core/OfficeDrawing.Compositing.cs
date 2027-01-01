namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>
    /// Used as an effect group, the drawing composites its elements over what the destination already shows instead
    /// of a transparent surface (a non-isolated group). The destination's own paint is taken out of the result again
    /// before the group's opacity, mask and blend mode apply. Raster output only; SVG has no such group.
    /// </summary>
    internal bool CompositesOverBackdrop { get; set; }

    /// <summary>
    /// Used as an effect group, each top-level element replaces the elements before it where it paints, and
    /// composites only with the group's initial backdrop (a knockout group). Raster output only.
    /// </summary>
    internal bool KnocksOutEarlierElements { get; set; }

    /// <summary>
    /// Creates a drawing whose alpha is the area each element covers, regardless of the opacity it paints with.
    /// Pixel alpha inside images counts as coverage.
    /// </summary>
    internal OfficeDrawing CreateCoverageDrawing() {
        OfficeDrawing coverage = Clone();
        coverage.ApplyColorTint(new PaintTint(OfficeColor.Black, fullOpacity: true));
        return coverage;
    }

    /// <summary>
    /// Set on a renderer's own working drawing: adding another drawing refers to its nested groups instead of copying
    /// them, so nested content keeps its identity. Nothing may edit the nested content of such a drawing.
    /// </summary>
    internal bool SharesNestedContent { get; init; }

    /// <summary>Adds content that other groups draw too, without copying it. Nothing may change the content or the clip afterwards.</summary>
    internal void AddSharedDrawing(OfficeDrawing content, double x, double y, OfficeClipPath clipPath, double contentOffsetX, double contentOffsetY) =>
        _elements.Add(OfficeDrawingGroup.CreateShared(content, x, y, clipPath, contentOffsetX, contentOffsetY));

    /// <summary>Drawing on the same canvas with <paramref name="count"/> of the elements, from <paramref name="start"/>, for rendering only.</summary>
    internal OfficeDrawing CreateElementRange(int start, int count) {
        var range = new OfficeDrawing(Width, Height) {
            SharesNestedContent = true, _fonts = CloneFonts(), TextShapingProvider = TextShapingProvider, TextShapingLanguage = TextShapingLanguage
        };
        for (int index = start; index < start + count; index++) range._elements.Add(_elements[index]);
        return range;
    }

    /// <summary>
    /// One element on the same canvas without the text it holds, for a picture of what an adapter cannot keep editable
    /// beside text that it writes itself. Text for which <paramref name="keepsText"/> is true stays.
    /// </summary>
    internal OfficeDrawing CreateElementWithoutText(OfficeDrawingElement element, Func<OfficeDrawingElement, bool>? keepsText = null) =>
        CreateElementsWithoutText(new[] { element }, keepsText);

    /// <summary>Copies some elements of this drawing into one drawing of the same size, without the text in them unless <paramref name="keepsText"/> says so.</summary>
    internal OfficeDrawing CreateElementsWithoutText(IEnumerable<OfficeDrawingElement> elements, Func<OfficeDrawingElement, bool>? keepsText = null) {
        var single = new OfficeDrawing(Width, Height);
        foreach (OfficeDrawingElement element in elements) {
            OfficeDrawingElement clone = element.CloneElement();
            clone.SourcePaintOrder = element.SourcePaintOrder;
            clone.SourceTextKey = element.SourceTextKey;
            single._elements.Add(clone);
        }
        if (keepsText != null) single._fonts = CloneFonts();
        single.RemoveText(keepsText);
        return single;
    }

    private void RemoveText(Func<OfficeDrawingElement, bool>? keepsText) {
        _elements.RemoveAll(element => element is (OfficeDrawingText or OfficeDrawingRichText) && keepsText?.Invoke(element) != true);
        for (int index = 0; index < _elements.Count; index++) {
            if (_elements[index] is OfficeDrawingEffectGroup effect) effect.InnerDrawing.RemoveText(keepsText);
            if (_elements[index] is not OfficeDrawingGroup group) continue;
            // Other groups can draw the same content, so this one gets its own copy.
            if (group.SharesContent) _elements[index] = group = new OfficeDrawingGroup(group.InnerDrawing, group.X, group.Y, group.ClipPath, group.ContentOffsetX, group.ContentOffsetY, group.FrameTransform);
            group.InnerDrawing.RemoveText(keepsText);
        }
    }

    /// <summary>Whether every painted color, image and nested group is opaque and composites with Normal blending.</summary>
    internal bool PaintsOnlyOpaqueNormal() {
        foreach (OfficeDrawingElement element in _elements) {
            if (!PaintsOpaqueNormal(element)) return false;
        }
        return true;
    }

    internal static bool PaintsOpaqueNormal(OfficeDrawingElement element) => element switch {
        OfficeDrawingShape { Shape: var shape } => IsOpaque(shape.FillColor) && IsOpaque(shape.StrokeColor) &&
            (shape.FillOpacity ?? 1D) >= 1D && (shape.StrokeOpacity ?? 1D) >= 1D && shape.Shadow == null && shape.Glow == null,
        OfficeDrawingText text => IsOpaque(text.Color) && IsOpaque(text.DecorationColor) && IsOpaque(text.OutlineStrokeColor),
        OfficeDrawingImage image => image.Opacity >= 1D && !image.IsSoftMasked,
        OfficeDrawingImagePattern pattern => pattern.Opacity >= 1D,
        OfficeDrawingTilingPattern tiling => tiling.Opacity >= 1D && tiling.InnerTile.PaintsOnlyOpaqueNormal(),
        OfficeDrawingGroup group => group.InnerDrawing.PaintsOnlyOpaqueNormal(),
        OfficeDrawingEffectGroup effect => effect.Opacity >= 1D && effect.BlendMode == OfficeBlendMode.Normal &&
            effect.SoftMask == null && effect.InnerDrawing.PaintsOnlyOpaqueNormal(),
        OfficeDrawingLink => true,
        _ => false
    };

    private static bool IsOpaque(OfficeColor? color) => color is null or { A: 0 or 255 };

    private readonly struct PaintTint {
        internal PaintTint(OfficeColor color, bool fullOpacity) { Color = color; FullOpacity = fullOpacity; }
        internal PaintTint(Func<OfficeColor, OfficeColor> map, Func<byte[], byte[]?> imageMap) : this(OfficeColor.Black, fullOpacity: false) {
            Map = map;
            ImageMap = imageMap;
        }
        internal OfficeColor Color { get; }
        internal bool FullOpacity { get; }
        /// <summary>Replaces each colour on its own instead of tinting everything with one colour.</summary>
        internal Func<OfficeColor, OfficeColor>? Map { get; }
        internal Func<byte[], byte[]?>? ImageMap { get; }
        internal double Opacity(double opacity) => FullOpacity ? 1D : opacity;
        internal OfficeColor Apply(OfficeColor source) => Map != null ? Map(source) :
            OfficeColor.FromRgba(Color.R, Color.G, Color.B, FullOpacity && source.A > 0 ? (byte)255 : source.A);
    }
}
