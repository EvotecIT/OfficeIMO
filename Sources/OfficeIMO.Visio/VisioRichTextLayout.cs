using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>Shared layout and background placement for native character-run adapters.</summary>
internal static class VisioRichTextLayout {
    // Visio keeps the font size and lets long text run past its block, so the layout has no height to fit.
    private const double UnlimitedHeight = 1e9D;

    /// <summary>Wraps the runs at the width of the text block, then moves the block's edges out to hold every line.</summary>
    internal static OfficeRichTextBlockLayout Create(VisioRichTextProjection projection, VisioTextStyle? style, double width,
        ref double y, ref double height, Func<string?, double, string?, OfficeFontStyle, double> measure,
        CancellationToken cancellationToken) {
        OfficeRichTextBlockLayout layout = projection.Paragraphs.Count > 0
            ? OfficeDrawingTextLayout.CreateParagraphs(projection.Paragraphs, width, UnlimitedHeight, measure, cancellationToken: cancellationToken)
            : OfficeTextLayoutEngine.LayoutStyledRichTextBlock(projection.Runs, width, UnlimitedHeight, 1.2D, measure, wrap: true,
                cancellationToken: cancellationToken);
        Grow(ref y, ref height, layout.Height, VisioDrawingTextAlignment.ToOfficeTextVerticalAlignment(style?.VerticalAlignment));
        return layout;
    }

    /// <summary>The same for text with one style.</summary>
    internal static OfficeTextBlockRenderPlan CreatePlan(string text, double fontSize, double x, double y, double width, double height,
        Func<string?, double, double> measure, OfficeAlignment alignment, OfficeTextVerticalAlignment verticalAlignment, double lineHeightFactor) {
        OfficeTextBlockLayout layout = OfficeTextLayoutEngine.FitWrappedText(text, fontSize, width, UnlimitedHeight, lineHeightFactor, fontSize, measure);
        Grow(ref y, ref height, layout.Height, verticalAlignment);
        return OfficeTextBlockRenderPlan.CreateFromCenter(layout, x, y, width, height, alignment, verticalAlignment);
    }

    // Text runs over at the edge it isn't aligned to, or over both edges when it is centered.
    private static void Grow(ref double y, ref double height, double needed, OfficeTextVerticalAlignment alignment) {
        double extra = needed - height;
        if (!(extra > 0D)) return;
        height = needed;
        if (alignment == OfficeTextVerticalAlignment.Top) y += extra / 2D;
        else if (alignment == OfficeTextVerticalAlignment.Bottom) y -= extra / 2D;
    }

    internal static OfficeTextBlockBackgroundBounds Background(OfficeRichTextBlockLayout layout,
        VisioRichTextProjection projection, VisioTextStyle? style, double x, double y, double width, double height,
        double paddingX, double paddingY) {
        double top = OfficeTextPlacement.ResolveTop(y - height / 2D, height, layout.Height,
            VisioDrawingTextAlignment.ToOfficeTextVerticalAlignment(style?.VerticalAlignment));
        if (projection.Paragraphs.Count > 0)
            return OfficeDrawingTextLayout.CreateParagraphBackgroundBounds(layout,
                x - width / 2D, top, paddingX, paddingY);
        return new OfficeTextBlockBackgroundBounds(
            OfficeTextPlacement.ResolveLineLeft(x - width / 2D, width, layout.Width, projection.RenderAlignment) - paddingX,
            top - paddingY, layout.Width + 2D * paddingX, layout.Height + 2D * paddingY);
    }
}
