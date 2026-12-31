using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Plans the pages of a constrained source while its children are laid out. When a page end moves a child, only
    /// the children from there on are laid out again. Without this, each moved child repeats the layout of all of
    /// them, which makes a long document cost its pages times its length. The completed children still pass
    /// <see cref="ProjectOrdinaryContent"/>, which finds anything that this plan leaves open.
    /// </summary>
    private sealed class OrdinaryChildPager {
        private readonly HtmlRenderLayoutEngine _engine;
        private readonly ConstrainedSourceProjection _context;
        private readonly ConstrainedInteriorRelayoutFrame _frame;
        private readonly HtmlRenderBoxStyle _style;
        private readonly bool _constrainedOwner;
        private readonly List<HtmlRenderFlowBlock> _children = new();
        private readonly List<double> _starts = new() { 0D };
        private readonly List<object> _boundaries = new();
        private readonly List<ChildFlowRestart> _restarts = new();
        private readonly HashSet<object> _consumedBoundaries = new();
        private readonly PagedFloatBoundary _boundary;
        // How many children share the margin at the start of the box. Zero until that margin is known.
        private int _leading;
        private bool _onPage;
        private bool _finished;
        private double _cursor;
        private double _available;
        private int _pageNumber;
        // The children that can still reach the current page, as one source.
        private int _first;
        private int _windowFirst;
        private int _windowEnd;
        private HtmlRenderFlowBlock? _window;

        internal OrdinaryChildPager(HtmlRenderLayoutEngine engine, ConstrainedSourceProjection context,
            HtmlRenderBoxStyle style, PagedFloatBoundary boundary, bool constrainedOwner) {
            _engine = engine;
            _context = context;
            _frame = context.InteriorRelayoutFrames.Peek();
            _style = style;
            _boundary = boundary;
            _constrainedOwner = constrainedOwner;
        }

        /// <summary>Records a state from which the following children can be laid out again.</summary>
        internal void Remember(int entry, int blocks, double flowHeight, AdjoiningMarginState margins) {
            if (!_finished) _restarts.Add(new ChildFlowRestart(entry, blocks, flowHeight, margins,
                _engine.CaptureLayoutState(), _context.Changed, _context.NeedsProjection));
        }

        /// <summary>Plans the pages that the children so far complete, and returns to the first child that a page end moves.</summary>
        internal bool TryRestart(List<HtmlRenderFlowBlock> blocks, bool complete, out ChildFlowRestart restart) {
            restart = default;
            if (_finished) return false;
            _engine.CheckCancellation();
            if (_context.FailedReason != null || !Append(blocks, complete)) return Finish();
            while (_leading > 0) {
                double limit = _cursor + _available;
                int last = _children.Count - 1;
                if (!complete && _starts[last] <= limit + 0.0001D) return false;
                bool atStart = _cursor <= 0.0001D;
                // Whether a kept box moves as a whole depends on its height.
                if (atStart && _style.AvoidBreakInside && _starts[last] <= _context.PageHeight + 0.0001D) return complete && Finish();
                if (!_engine.IsProjectedPage(_context, _pageNumber)) return Finish();
                HtmlRenderFlowBlock window = ResolveWindow();
                if (complete && window.PagedPaintExtent - _cursor <= _available + 0.0001D) return Finish();
                if (!_engine.TryCutOrdinaryPage(_context, window, _cursor, _available, atStart, movesOwnKeep: false,
                    _consumedBoundaries, out OrdinaryPageCut page)) return Finish();
                if (page.Gap > 0.0001D) {
                    int moved = page.MovesEntry || page.InitialEmptyRun || page.TerminalOwnedAfter ? -1 : FindMovedChild(page);
                    if (moved < 0 || EntryOf(_children[moved]) is not { } entry || _frame.EntryGaps.ContainsKey(entry)) return Finish();
                    _frame.EntryGaps.Add(entry, new ConstrainedScheduledEntry(page.Gap));
                    restart = ReturnTo(moved);
                    return true;
                }
                if (page.Boundary != null) _consumedBoundaries.Add(page.Boundary);
                _cursor = page.Cut;
                _available = _context.PageHeight;
                _pageNumber++;
                while (_first < last && _starts[_first] + ResolveNormalFlowPaintExtent(_children[_first]) <= _cursor + 0.0001D
                    && _starts[_first + 1] <= _cursor + 0.0001D) _first++;
            }
            return false;
        }

        private bool Finish() {
            _finished = true;
            return false;
        }

        /// <summary>Adds the new children where their parent places them. False means that this plan does not apply.</summary>
        private bool Append(List<HtmlRenderFlowBlock> blocks, bool complete) {
            for (int index = _children.Count; index < blocks.Count; index++) {
                HtmlRenderFlowBlock child = blocks[index];
                _engine.ChargeLayoutOperation("constrained child page planning");
                // Content that moves back over earlier children has no single page order.
                if (child.NormalFlowAdvance < -0.0001D || IsFloatOnlyBlock(child)) return false;
                _children.Add(child);
                _boundaries.Add(new OrdinaryFlowBoundary(EntryOf(child, any: true),
                    index > 0 && HasPaintOverhang(_children[index - 1])));
                if (_leading == 0 && !TryStart(complete)) continue;
                if (_children.Count == _starts.Count) _starts.Add(_starts[index] + _children[index].NormalFlowAdvance);
            }
            return _leading == 0 || !_constrainedOwner || _children[0].PagedSourceEntryGap <= 0.0001D;
        }

        /// <summary>Finds where the content starts, once the margins that collapse with those of the parent are known.</summary>
        private bool TryStart(bool complete) {
            HtmlRenderFlowBlock last = _children[_children.Count - 1];
            if (!complete && last.HasCollapsibleMargins && last.CollapsesThrough) return false;
            PagedFloatBoundary boundary = _boundary;
            _leading = _children.Count;
            if (CanCollapseParentMargin(_style, top: true) && _children[0].HasCollapsibleMargins) {
                int first = 0;
                HtmlCollapsedMargin margin = _engine.CollapseLeadingChildMargins(_children, ref first, storesPlacement: false);
                boundary = boundary.Shift(new HtmlCollapsedMargin(_style.MarginTop).Combine(margin).Value - _style.MarginTop);
            }
            for (int index = 0; index < _children.Count; index++) _starts.Add(_starts[index] + _children[index].NormalFlowAdvance);
            if (_onPage) return true;
            _onPage = true;
            _available = boundary.RemainingHeight;
            _pageNumber = _context.PageNumber + _engine.SkipPages(ref _available, _context.PageHeight);
            return true;
        }

        private HtmlRenderFlowBlock ResolveWindow() {
            if (_window != null && _windowFirst == _first && _windowEnd == _children.Count) return _window;
            var flow = new ChildFlowFacts { Height = _starts[_first] };
            double extent = 0D;
            _boundaries.Add(new object());
            for (int index = _first; index < _children.Count; index++) {
                extent = Math.Max(extent, flow.Height + ResolveNormalFlowPaintExtent(_children[index]));
                _engine.AppendChildFlow(flow, _children, index, _boundaries);
            }
            _boundaries.RemoveAt(_boundaries.Count - 1);
            _windowFirst = _first;
            _windowEnd = _children.Count;
            // Pages are planned from the break records alone.
            return _window = _engine.CreateOrdinarySource(flow, Array.Empty<HtmlRenderVisual>(), 0D, _style, string.Empty,
                Math.Max(flow.Height, extent)).ForPagination();
        }

        private int FindMovedChild(OrdinaryPageCut page) {
            for (int index = _first; index < _children.Count; index++) {
                _engine.ChargeLayoutOperation("constrained interior child-entry ownership");
                if (EntryOf(_children[index]) is { } entry && (page.Overlap != null
                    ? ReferenceEquals(entry, page.Overlap.FollowingSourceEntry)
                    : Math.Abs(_starts[index] - page.Cut) <= 0.0001D)) return index;
            }
            return -1;
        }

        private ChildFlowRestart ReturnTo(int child) {
            int index = _restarts.Count - 1;
            while (_restarts[index].Blocks > child) index--;
            ChildFlowRestart restart = _restarts[index];
            _restarts.RemoveRange(index, _restarts.Count - index);
            for (int redone = restart.Blocks; redone < _children.Count; redone++) {
                if (EntryOf(_children[redone], any: true) is { } entry
                    && _frame.EntryGaps.TryGetValue(entry, out ConstrainedScheduledEntry? scheduled)) scheduled.Applied = false;
            }
            // The children before the restart are read again when they share the margin at the start with a later one.
            int kept = restart.Blocks < _leading ? 0 : restart.Blocks;
            if (kept == 0) _leading = 0;
            _children.RemoveRange(kept, _children.Count - kept);
            _boundaries.RemoveRange(kept, _boundaries.Count - kept);
            _starts.RemoveRange(kept + 1, _starts.Count - kept - 1);
            _first = Math.Min(_first, kept);
            _window = null;
            _engine.RestoreLayoutState(restart.Layout, "constrained child page restoration");
            _context.Changed = restart.Changed;
            _context.NeedsProjection = restart.NeedsProjection;
            return restart;
        }

        private static INode? EntryOf(HtmlRenderFlowBlock child, bool any = false) =>
            any || child.PagedPaintExtent > 0.0001D ? child.SourceEntryNode ?? child.OwnerElement : null;
    }

    /// <summary>The state of block flow before one of its entries.</summary>
    private readonly record struct ChildFlowRestart(int Entry, int Blocks, double FlowHeight, AdjoiningMarginState Margins,
        LayoutStateCheckpoint Layout, bool Changed, bool NeedsProjection);
}
