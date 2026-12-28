using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed class ColPagedFlow : ColItem {
        public PagedFlowBlock Block = null!;
        public PagedFlowRun? Run;
        public ColPagedFlow() { Kind = "P"; }
    }

    /// <summary>A layout that is being placed. Its frame heights are known only up to the current frame.</summary>
    private sealed class PagedFlowRun {
        private const int MaximumExactLayouts = 8;

        internal PagedFlowRun(PagedFlowBlock block, double width, double startOffset, double firstFrame, double laterFrames, CancellationToken cancellationToken) {
            _flow = block.Flow;
            _width = width;
            _startOffset = startOffset;
            _frameHeights = new List<double> { firstFrame, laterFrames };
            Layout = _flow.Layout(width, startOffset, _frameHeights.ToArray(), cancellationToken);
        }

        private readonly PdfPagedFlow _flow;
        private readonly double _width;
        private readonly double _startOffset;
        private readonly List<double> _frameHeights;
        private double _lowestFrame = double.PositiveInfinity;
        private int _layouts;

        internal PdfPagedFlowLayout Layout { get; private set; }

        /// <summary>
        /// Lays the rest out again when a frame turns out lower than expected, for example below a taller header.
        /// The fragments before it are on their pages already, so a layout that would change them is not used.
        /// </summary>
        /// <returns>Whether the fragment of this frame fits.</returns>
        internal bool Continue(int frame, double height, double laterFrames, CancellationToken cancellationToken) {
            double expected = _frameHeights[Math.Min(frame, _frameHeights.Count - 1)];
            if (Layout.Fragments[frame].Height <= height + .001D && (frame == Layout.Fragments.Count - 1 || expected <= height + .001D)) return true;
            while (_frameHeights.Count <= frame) _frameHeights.Add(expected);
            _frameHeights.RemoveRange(frame, _frameHeights.Count - frame);
            _frameHeights.Add(height);
            // Where every page has another height, the lowest one fits them all without another layout per page.
            _lowestFrame = Math.Min(_lowestFrame, height);
            _frameHeights.Add(++_layouts < MaximumExactLayouts ? laterFrames : Math.Min(laterFrames, _lowestFrame));
            PdfPagedFlowLayout next = _flow.Layout(_width, _startOffset, _frameHeights.ToArray(), cancellationToken);
            bool fits = Layout.Fragments[frame].Height <= height + .001D;
            if (next.Fragments.Count <= frame) return fits;
            for (int index = 0; index < frame; index++)
                if (next.Fragments[index].Items.Count != Layout.Fragments[index].Items.Count) return fits;
            Layout = next;
            return true;
        }
    }

    private sealed partial class LayoutContext {
        /// <summary>Tolerance that keeps content measured for a frame from breaking inside the same frame.</summary>
        private const double PagedFlowSlack = .05D;

        /// <summary>Less space than this is not worth starting in.</summary>
        private const double MinimumPagedFlowSpace = 4D;

        private PdfPagedFlowLayout MeasurePagedFlow(PagedFlowBlock block, double frameWidth) =>
            block.Flow.Layout(frameWidth, 0D, new[] { Math.Max(1D, GetMaximumBlockContinuationHeight()) + PagedFlowSlack }, cancellationToken);

        private void RenderPagedFlowBlock(PagedFlowBlock block) {
            double closing = GetClosingContainerPadding();
            double Available() => Math.Max(1D, y - FootnoteBodyBottom - closing) + PagedFlowSlack;
            double LaterFrames() => Math.Max(1D, GetMaximumBlockContinuationHeight() - closing) + PagedFlowSlack;
            if (isolatedFrameDepth == 0 && y - FootnoteBodyBottom - closing < MinimumPagedFlowSpace
                && (HasPageFootnotes || y < GetCurrentFramePageStartY() - .001D)) NewBlockFrame();
            double offset = Math.Max(0D, GetCurrentFramePageStartY() - y);
            var run = new PagedFlowRun(block, width, offset, offset + Available(), LaterFrames(), cancellationToken);
            for (int frame = 0; frame < run.Layout.Fragments.Count; frame++) {
                if (frame > 0) {
                    cancellationToken.ThrowIfCancellationRequested();
                    NewPage();
                    if (!run.Continue(frame, Available(), LaterFrames(), cancellationToken)) ReportPagedFlowOverflow();
                }
                PdfPagedFlowFragment fragment = run.Layout.Fragments[frame];
                PaintPagedFlowFragment(fragment, run.Layout, currentOpts.MarginLeft.ToPoints(), y + (frame == 0 ? offset : 0D), y);
                y -= Math.Min(fragment.Height, Math.Max(0D, y - FootnoteBodyBottom));
            }
            block.Flow.AddDiagnostics(run.Layout, currentOpts);
        }

        /// <summary>Places the next fragment in a row column. Returns false when the rest waits for the next page.</summary>
        private bool TryRenderColumnPagedFlow(ColPagedFlow item, ref int frame, List<ColumnGroup> activeGroups, double columnX,
            double closingPadding, ref double cursor, ref double remaining, ref double consumed) {
            double available = remaining - closingPadding;
            double laterFrames = Math.Max(1D, GetFullPageContentHeight() - GetColumnReservation(activeGroups) - closingPadding) + PagedFlowSlack;
            double offset = 0D;
            if (frame == 0) {
                bool canMove = isolatedFrameDepth == 0 && (consumed > .001D || y < GetCurrentFramePageStartY() - .001D);
                if (canMove && available < MinimumPagedFlowSpace) return false;
                available = Math.Max(1D, available) + PagedFlowSlack;
                offset = canMove ? Math.Max(0D, laterFrames - available) : 0D;
                item.Run = new PagedFlowRun(item.Block, item.ColumnWidth, offset, offset + available, laterFrames, cancellationToken);
            } else {
                if (!item.Run!.Continue(frame, Math.Max(1D, available) + PagedFlowSlack, laterFrames, cancellationToken)) ReportPagedFlowOverflow();
            }
            PdfPagedFlowLayout layout = item.Run.Layout;
            PdfPagedFlowFragment fragment = layout.Fragments[frame];
            PaintPagedFlowFragment(fragment, layout, columnX, cursor + offset, cursor);
            ConsumeColumnSpace(Math.Min(fragment.Height, Math.Max(0D, remaining)), ref cursor, ref remaining, ref consumed);
            if (++frame < layout.Fragments.Count) return false;
            frame = 0;
            item.Block.Flow.AddDiagnostics(layout, currentOpts);
            return true;
        }

        private void ReportPagedFlowOverflow() => currentOpts.AddUnassessedLayoutWarning("content-page-overflow", "content",
            "Content that was laid out for a taller page reaches past the end of a page that turned out lower.");

        private void PaintPagedFlowFragment(PdfPagedFlowFragment fragment, PdfPagedFlowLayout layout, double contentX, double frameTop, double top) {
            if (fragment.Items.Count == 0) return;
            EnsurePage();
            RecordFlowPlacement(top);
            RenderCanvasEffect(new PdfCanvasEffectItem(fragment.Items,
                OfficeTransform.Translate(contentX - layout.ItemsLeft, currentOpts.PageHeight.ToPoints() - frameTop), 1D, OfficeBlendMode.Normal));
        }
    }
}
