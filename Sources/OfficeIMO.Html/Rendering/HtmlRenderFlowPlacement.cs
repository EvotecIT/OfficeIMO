namespace OfficeIMO.Html;

/// <summary>
/// Places a paged layout in the flow of another document: it starts partway down the first frame, continues in frames
/// of the given sizes, and reports where it ends. Page rules, page margins and page backgrounds belong to the host.
/// </summary>
internal sealed class HtmlRenderFlowPlacement {
    /// <summary>Paint space kept on both sides of the content, so shadows and outlines at its edges are not cut.</summary>
    internal const double PaintBleed = 48D;

    private readonly IReadOnlyList<(double Width, double Height)> _frames;
    private readonly int _repeating;

    /// <param name="startOffset">Space already used at the top of the first frame.</param>
    /// <param name="frames">Content width and full height of each frame in CSS pixels.</param>
    /// <param name="repeating">How many of the last frames repeat for the rest of the content.</param>
    internal HtmlRenderFlowPlacement(double startOffset, IReadOnlyList<(double Width, double Height)> frames, int repeating = 1) {
        StartOffset = startOffset;
        _frames = frames;
        _repeating = repeating;
    }

    internal double StartOffset { get; }

    /// <summary>Where the content ends on the last page. The last layout pass sets it.</summary>
    internal double End { get; set; }

    /// <summary>Height of the smallest piece the content can start with. The last layout pass sets it.</summary>
    internal double FirstPieceHeight { get; set; }

    internal double FrameWidth(int pageNumber) => Frame(pageNumber).Width;
    internal double FrameHeight(int pageNumber) => Frame(pageNumber).Height;

    internal HtmlCssPageGeometry CreateGeometry(int pageNumber) => new HtmlCssPageGeometry(
        FrameWidth(pageNumber) + PaintBleed * 2D, FrameHeight(pageNumber), HtmlRenderMargins.FromCssPageRule(PaintBleed, 0D, PaintBleed, 0D));

    private (double Width, double Height) Frame(int pageNumber) {
        int index = Math.Max(1, pageNumber) - 1;
        return _frames[index < _frames.Count ? index : _frames.Count - _repeating + (index - _frames.Count) % _repeating];
    }
}
