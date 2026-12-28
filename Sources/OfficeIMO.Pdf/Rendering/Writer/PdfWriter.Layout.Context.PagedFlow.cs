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

        internal PagedFlowRun(PagedFlowBlock block, double startOffset, PdfPagedFlowFrame first, IReadOnlyList<PdfPagedFlowFrame> later, int repeating,
            CancellationToken cancellationToken) {
            _flow = block.Flow;
            _startOffset = startOffset;
            _frames = new List<PdfPagedFlowFrame> { first };
            _frames.AddRange(later);
            _repeating = repeating;
            Layout = _flow.Layout(startOffset, _frames.ToArray(), repeating, cancellationToken);
        }

        private readonly PdfPagedFlow _flow;
        private readonly double _startOffset;
        private readonly List<PdfPagedFlowFrame> _frames;
        private int _repeating;
        private double _lowestFrame = double.PositiveInfinity;
        private int _layouts;

        internal PdfPagedFlowLayout Layout { get; private set; }

        /// <summary>
        /// Lays the rest out again when a frame turns out lower than expected or has another width, for example below a taller header.
        /// The fragments before it are on their pages already, so a layout that would change them is not used.
        /// </summary>
        /// <returns>Whether the fragment of this frame fits.</returns>
        internal bool Continue(int frame, PdfPagedFlowFrame actual, IReadOnlyList<PdfPagedFlowFrame> later, int repeating, CancellationToken cancellationToken) {
            PdfPagedFlowFrame expected = _frames[frame < _frames.Count ? frame : _frames.Count - _repeating + (frame - _frames.Count) % _repeating];
            bool sameWidth = Math.Abs(expected.Width - actual.Width) <= .001D;
            bool fits = sameWidth && Layout.Fragments[frame].Height <= actual.Height + .001D;
            if (fits && (frame == Layout.Fragments.Count - 1 || expected.Height <= actual.Height + .001D)) return true;
            while (_frames.Count <= frame) _frames.Add(_frames[_frames.Count - _repeating]);
            _frames.RemoveRange(frame, _frames.Count - frame);
            _frames.Add(actual);
            // Where every page has another height, the lowest one fits them all without another layout per page.
            _lowestFrame = Math.Min(_lowestFrame, actual.Height);
            bool exact = ++_layouts < MaximumExactLayouts;
            _frames.AddRange(later.Select(next => exact ? next : next with { Height = Math.Min(next.Height, _lowestFrame) }));
            _repeating = repeating;
            PdfPagedFlowLayout changed = _flow.Layout(_startOffset, _frames.ToArray(), repeating, cancellationToken);
            if (changed.Fragments.Count <= frame) return fits;
            for (int index = 0; index < frame; index++)
                if (changed.Fragments[index].Items.Count != Layout.Fragments[index].Items.Count) return fits;
            Layout = changed;
            return true;
        }
    }

    /// <summary>
    /// Names in placed content are only unique within it. A name that the document uses already gets a number, and fields
    /// that belong together, such as radio buttons, keep the same name.
    /// </summary>
    private static void SeparateScopedFormFieldNames(IReadOnlyList<LayoutResult.Page> pages) {
        FormFieldAnnotation[] scoped = pages.SelectMany(page => page.FormFields).Where(field => field.NameScope != null).ToArray();
        if (scoped.Length == 0) return;
        var used = new HashSet<string>(pages.SelectMany(page => page.FormFields).Where(field => field.NameScope == null).Select(field => field.Name), StringComparer.Ordinal);
        var next = new Dictionary<string, int>(StringComparer.Ordinal);
        var names = new Dictionary<(object Scope, string Name), string>();
        foreach (FormFieldAnnotation field in scoped) {
            var key = (field.NameScope!, field.Name);
            if (!names.TryGetValue(key, out string? name)) {
                name = field.Name;
                int number = next.TryGetValue(field.Name, out int known) ? known : 2;
                while (!used.Add(name)) name = field.Name + "-" + (number++).ToString(System.Globalization.CultureInfo.InvariantCulture);
                next[field.Name] = number;
                names.Add(key, name);
            }
            field.Name = name;
        }
    }

    private sealed partial class LayoutContext {
        /// <summary>Tolerance that keeps content measured for a frame from breaking inside the same frame.</summary>
        private const double PagedFlowSlack = .05D;

        /// <summary>Less space than this is not worth starting in.</summary>
        private const double MinimumPagedFlowSpace = 4D;

        private PdfPagedFlowLayout MeasurePagedFlow(PagedFlowBlock block, double frameWidth) =>
            block.Flow.Layout(0D, new[] { new PdfPagedFlowFrame(frameWidth, Math.Max(1D, GetMaximumBlockContinuationHeight()) + PagedFlowSlack) }, 1, cancellationToken);

        private void RenderPagedFlowBlock(PagedFlowBlock block) {
            double closing = GetClosingContainerPadding();
            double Available() => Math.Max(1D, y - FootnoteBodyBottom - closing) + PagedFlowSlack;
            double inset = activeColumnFlow is { } columns ? columns.Widths[columns.ColumnIndex] - width : 0D;
            int repeating = activeColumnFlow?.Widths.Length ?? 1;
            // The columns after this one on the page come first, then whole sets of columns on later pages.
            PdfPagedFlowFrame[] LaterFrames() {
                double height = Math.Max(1D, GetMaximumBlockContinuationHeight() - closing) + PagedFlowSlack;
                return activeColumnFlow is not { } scope ? new[] { new PdfPagedFlowFrame(width, height) }
                    : scope.Widths.Skip(scope.ColumnIndex + 1).Concat(scope.Widths)
                        .Select(column => new PdfPagedFlowFrame(Math.Max(1D, column - inset), height)).ToArray();
            }
            if (isolatedFrameDepth == 0 && y - FootnoteBodyBottom - closing < MinimumPagedFlowSpace
                && (HasPageFootnotes || y < GetCurrentFramePageStartY() - .001D)) NewBlockFrame();
            double offset = Math.Max(0D, GetCurrentFramePageStartY() - y);
            var run = new PagedFlowRun(block, offset, new PdfPagedFlowFrame(width, offset + Available()), LaterFrames(), repeating, cancellationToken);
            for (int frame = 0; frame < run.Layout.Fragments.Count; frame++) {
                if (frame > 0) {
                    cancellationToken.ThrowIfCancellationRequested();
                    NewPage();
                    if (!run.Continue(frame, new PdfPagedFlowFrame(width, Available()), LaterFrames(), repeating, cancellationToken)) ReportPagedFlowOverflow();
                }
                PdfPagedFlowFragment fragment = run.Layout.Fragments[frame];
                PaintPagedFlowFragment(block, run, fragment, currentOpts.MarginLeft.ToPoints(), y + (frame == 0 ? offset : 0D), y);
                y -= Math.Min(fragment.Height, Math.Max(0D, y - FootnoteBodyBottom));
            }
            block.Flow.AddDiagnostics(run.Layout, currentOpts);
        }

        /// <summary>Places the next fragment in a row column. Returns false when the rest waits for the next page.</summary>
        private bool TryRenderColumnPagedFlow(ColPagedFlow item, ref int frame, List<ColumnGroup> activeGroups, double columnX,
            double closingPadding, ref double cursor, ref double remaining, ref double consumed) {
            double available = remaining - closingPadding;
            double laterHeight = Math.Max(1D, GetFullPageContentHeight() - GetColumnReservation(activeGroups) - closingPadding) + PagedFlowSlack;
            PdfPagedFlowFrame[] laterFrames = { new(item.ColumnWidth, laterHeight) };
            double offset = 0D;
            if (frame == 0) {
                bool canMove = isolatedFrameDepth == 0 && (consumed > .001D || y < GetCurrentFramePageStartY() - .001D);
                if (canMove && available < MinimumPagedFlowSpace) return false;
                available = Math.Max(1D, available) + PagedFlowSlack;
                offset = canMove ? Math.Max(0D, laterHeight - available) : 0D;
                item.Run = new PagedFlowRun(item.Block, offset, new PdfPagedFlowFrame(item.ColumnWidth, offset + available), laterFrames, 1, cancellationToken);
            } else {
                if (!item.Run!.Continue(frame, new PdfPagedFlowFrame(item.ColumnWidth, Math.Max(1D, available) + PagedFlowSlack), laterFrames, 1, cancellationToken)) ReportPagedFlowOverflow();
            }
            PdfPagedFlowLayout layout = item.Run.Layout;
            PdfPagedFlowFragment fragment = layout.Fragments[frame];
            PaintPagedFlowFragment(item.Block, item.Run, fragment, columnX, cursor + offset, cursor);
            ConsumeColumnSpace(Math.Min(fragment.Height, Math.Max(0D, remaining)), ref cursor, ref remaining, ref consumed);
            if (++frame < layout.Fragments.Count) return false;
            frame = 0;
            item.Block.Flow.AddDiagnostics(layout, currentOpts);
            return true;
        }

        private void ReportPagedFlowOverflow() => currentOpts.AddUnassessedLayoutWarning("content-page-overflow", "content",
            "Content that was laid out for a larger page reaches past the end of a page or column that turned out smaller.");

        private void PaintPagedFlowFragment(PagedFlowBlock block, PagedFlowRun run, PdfPagedFlowFragment fragment, double contentX, double frameTop, double top) {
            if (fragment.Items.Count == 0) return;
            EnsurePage();
            RecordFlowPlacement(top);
            block.Flow.AddFontsTo(currentOpts);
            int firstField = currentPage!.FormFields.Count;
            RenderCanvasEffect(new PdfCanvasEffectItem(fragment.Items,
                OfficeTransform.Translate(contentX - run.Layout.ItemsLeft, currentOpts.PageHeight.ToPoints() - frameTop), 1D, OfficeBlendMode.Normal));
            for (int index = firstField; index < currentPage.FormFields.Count; index++) currentPage.FormFields[index].NameScope = run;
        }
    }
}
