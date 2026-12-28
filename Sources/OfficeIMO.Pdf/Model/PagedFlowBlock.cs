namespace OfficeIMO.Pdf;

/// <summary>Places content that another layout engine breaks over pages between the other blocks of the flow.</summary>
internal sealed class PagedFlowBlock : IPdfBlock {
    internal PagedFlowBlock(PdfPagedFlow flow) => Flow = flow;

    internal PdfPagedFlow Flow { get; }
}

/// <summary>Content that lays itself out for the width and the pages it gets. Lengths are PDF points.</summary>
internal abstract class PdfPagedFlow {
    /// <summary>
    /// Lays the content out from <paramref name="startOffset"/> below the top of the first frame.
    /// The last <paramref name="repeating"/> of the <paramref name="frames"/> repeat for the rest of the content.
    /// </summary>
    internal abstract PdfPagedFlowLayout Layout(double startOffset, IReadOnlyList<PdfPagedFlowFrame> frames, int repeating,
        System.Threading.CancellationToken cancellationToken);

    /// <summary>The painted items of the first layout, for checks of the text and its fonts.</summary>
    internal abstract IReadOnlyList<PdfCanvasItem> PreflightItems { get; }

    /// <summary>Makes the fonts of the layouts available to the page that paints them.</summary>
    internal abstract void AddFontsTo(PdfCreateOptions options);

    /// <summary>What the layouts used by an output have to report.</summary>
    internal abstract void AddDiagnostics(PdfPagedFlowLayout layout, PdfCreateOptions options);
}

/// <summary>The space one page or column offers.</summary>
internal readonly record struct PdfPagedFlowFrame(double Width, double Height);

/// <param name="Fragments">One entry for each frame. The first can be empty when nothing fits in the rest of its frame.</param>
/// <param name="FirstPieceHeight">Height of the smallest piece the content can start with.</param>
/// <param name="ItemsLeft">Distance from the left edge of the items' coordinates to the left edge of the content.</param>
internal record PdfPagedFlowLayout(IReadOnlyList<PdfPagedFlowFragment> Fragments, double FirstPieceHeight, double ItemsLeft) {
    internal double Height => Fragments.Sum(fragment => fragment.Height);
}

/// <param name="Items">Items in top-left coordinates that start at the top of the frame.</param>
/// <param name="Height">Height the fragment takes in its frame, without the space above it.</param>
internal sealed record PdfPagedFlowFragment(IReadOnlyList<PdfCanvasItem> Items, double Height);
