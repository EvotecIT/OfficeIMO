namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// The blocks laid out in the frame of an inline drawing whose line is written: the upper left corner of the drawing, and the
    /// structure element of the text it stands in.
    /// </summary>
    private readonly record struct InlineFrame(PdfCanvasFlowItem Content, double Left, double Top, PageStructElement? Parent, bool SuppressAccessibility);

    /// <summary>The height that blocks take at a width, or null when they can only be laid out.</summary>
    internal static double? MeasureFlowHeight(IReadOnlyList<IPdfBlock> blocks, double width, PdfCreateOptions options) {
        using var context = new LayoutContext(options, isRunningContent: true);
        return context.MeasureSeparateFlow(blocks, width);
    }

    /// <summary>
    /// The element that takes the blocks of a frame which stands in the text of <paramref name="index"/>. A paragraph cannot hold
    /// paragraphs, so there the frame follows the paragraph in the element that holds it.
    /// </summary>
    private static PageStructElement? ResolveInlineFrameParent(LayoutResult.Page? page, int? index) {
        if (page == null || index is not { } start) return null;
        PageStructElement? element = page.StructElements[start];
        while (element != null && element.StructureType is not ("TD" or "TH" or "LBody" or "Div" or "Sect" or "Part" or "Note" or "FENote" or "Aside"))
            element = element.ParentElementIndex is { } parent ? page.StructElements[parent] : element.ParentElement;
        return element;
    }

    private sealed partial class LayoutContext {
        internal double? MeasureSeparateFlow(IReadOnlyList<IPdfBlock> blocks, double frameWidth) {
            currentPage = new LayoutResult.Page { Options = currentOpts };
            width = frameWidth;
            y = yStart = currentOpts.PageHeight.ToPoints();
            return MeasureBlockSequence(blocks, 0D, frameWidth, currentOpts.DefaultFontSize.ToPoints());
        }

        /// <summary>
        /// Paints the blocks in the inline drawings of the lines written last. Like Word, the text of such a box is cut by the box
        /// alone and not by the line or cell the box stands in.
        /// </summary>
        private void PaintInlineFrames() {
            if (currentPage?.InlineFrames is not { Count: > 0 } pending) return;
            InlineFrame[] frames = pending.ToArray();
            pending.Clear();
            foreach (InlineFrame frame in frames) {
                (bool wrappers, bool structure) = (_suppressCanvasAccessibilityWrappers, _suppressCanvasStructureRegistration);
                _suppressCanvasAccessibilityWrappers |= frame.SuppressAccessibility;
                _suppressCanvasStructureRegistration |= frame.SuppressAccessibility;
                try { RenderCanvasFlow(frame.Content.MovedBy(frame.Left, currentOpts.PageHeight.ToPoints() - frame.Top), frame.Parent); }
                finally { (_suppressCanvasAccessibilityWrappers, _suppressCanvasStructureRegistration) = (wrappers, structure); }
            }
        }
    }
}
