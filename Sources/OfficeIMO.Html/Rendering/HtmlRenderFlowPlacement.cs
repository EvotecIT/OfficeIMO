namespace OfficeIMO.Html;

/// <summary>
/// Places a paged layout in the flow of another document: it starts partway down the first frame, continues in frames
/// of the given heights, and reports where it ends. Page rules, page margins and page backgrounds belong to the host.
/// </summary>
internal sealed class HtmlRenderFlowPlacement {
    /// <summary>Paint space kept on both sides of the content, so shadows and outlines at its edges are not cut.</summary>
    internal const double PaintBleed = 48D;

    private readonly IReadOnlyList<double> _frameHeights;

    /// <param name="width">Content width in CSS pixels.</param>
    /// <param name="startOffset">Space already used at the top of the first frame.</param>
    /// <param name="frameHeights">Full height of each frame; the last one repeats.</param>
    internal HtmlRenderFlowPlacement(double width, double startOffset, IReadOnlyList<double> frameHeights) {
        Width = width;
        StartOffset = startOffset;
        _frameHeights = frameHeights;
    }

    internal double Width { get; }
    internal double StartOffset { get; }

    /// <summary>Where the content ends on the last page. The last layout pass sets it.</summary>
    internal double End { get; set; }

    /// <summary>Height of the smallest piece the content can start with. The last layout pass sets it.</summary>
    internal double FirstPieceHeight { get; set; }

    internal double FrameHeight(int pageNumber) =>
        _frameHeights[Math.Min(Math.Max(1, pageNumber), _frameHeights.Count) - 1];

    internal HtmlCssPageGeometry CreateGeometry(int pageNumber) => new HtmlCssPageGeometry(
        Width + PaintBleed * 2D, FrameHeight(pageNumber), HtmlRenderMargins.FromCssPageRule(PaintBleed, 0D, PaintBleed, 0D));
}
