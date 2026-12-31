namespace OfficeIMO.Html;

/// <summary>
/// Temporary border-box geometry used to measure paginated scrollable overflow.
/// It follows the same translation, clipping and effect groups as paint, but is
/// removed before the retained document is exposed to any backend or caller.
/// A box with a decoration also tells pages and columns how to paint its parts.
/// </summary>
internal sealed class HtmlRenderLayoutBox : HtmlRenderVisual {
    internal HtmlRenderLayoutBox(double x, double y, double width, double height,
        int paintOrder, string? source, double? layoutY = null, bool isAbsolutePrintOverflow = false)
        : base(HtmlRenderVisualKind.Shape, x, y, width, height, paintOrder, null, source, layoutY) {
        IsAbsolutePrintOverflow = isAbsolutePrintOverflow;
    }

    internal HtmlRenderLayoutBox(HtmlRenderPackedVisuals.Reader reader) : base(HtmlRenderVisualKind.Shape, reader) =>
        IsAbsolutePrintOverflow = reader.Structure() != 0;

    internal override bool TryPack(HtmlRenderPackedVisuals.Writer writer) {
        if (BoxDecoration != null) return false;
        PackCommon(writer, LayoutBoxKind);
        writer.Structure(IsAbsolutePrintOverflow ? 1 : 0);
        return true;
    }

    internal bool IsAbsolutePrintOverflow { get; private set; }

    internal void MarkAbsolutePrintOverflow() => IsAbsolutePrintOverflow = true;

    internal override HtmlRenderVisual TranslateCore(double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderLayoutBox(X + offsetX, Y + offsetY, Width, Height, paintOrder, Source,
            LayoutY + offsetY, IsAbsolutePrintOverflow);

    internal override HtmlRenderVisual TranslatePaintCore(double offsetX, double offsetY, int paintOrder) =>
        new HtmlRenderLayoutBox(X + offsetX, Y + offsetY, Width, Height, paintOrder, Source,
            LayoutY, IsAbsolutePrintOverflow);

    internal override HtmlRenderVisual TranslateThrough(HtmlRenderOffset[] offsets, int paintOrder) {
        double x = X, y = Y, layoutY = LayoutY;
        foreach (HtmlRenderOffset offset in offsets) {
            x += offset.X;
            y += offset.Y;
            if (!offset.PaintOnly) layoutY += offset.Y;
        }
        return CopyStackingContextTo(new HtmlRenderLayoutBox(x, y, Width, Height, paintOrder, Source, layoutY, IsAbsolutePrintOverflow));
    }
}
