using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Pages divide an absolutely positioned box on their own: it keeps its distance from its containing block and continues
/// on the following pages, also below the end of that block. The flow holds only markers for the edges of the containing
/// block. The box is laid out and painted at them when the pages of the flow are known.
/// </summary>
internal sealed partial class HtmlRenderLayoutEngine {
    private readonly Dictionary<string, PositionedAnchor> _positionedAnchors = new(StringComparer.Ordinal);
    // Where the pages placed the parts of the top-level blocks, for boxes that keep their place in the flow.
    private readonly List<RootFlowFragment> _rootFlowFragments = new();
    // Page floats, footnotes, running elements and fixed boxes are painted whole.
    private int _undividedLayoutDepth;
    private bool _slicesOnlyAnchors;
    // Pages also divide the boxes that take their place from a whole set of columns rather than from the content of one.
    private IElement? _paintedColumns;

    private void ResetPositionedAnchors() {
        _positionedAnchors.Clear();
        _rootFlowFragments.Clear();
    }

    /// <summary>Whether the pages place this box, rather than the block or the column around it.</summary>
    private bool IsPlacedByPages(PositionedElementRequest request) => _options.Mode == HtmlRenderMode.Paged
        && request.Style.Position == "absolute" && !request.IsViewportFixed
        && _columnContentDepth == 0 && (_columnSourceFlowContext == null || ReferenceEquals(request.ContainingBlock, _paintedColumns)) && _undividedLayoutDepth == 0
        && !ReferenceEquals(request.Element, _document.Body) && !ReferenceEquals(request.Element, _document.DocumentElement)
        && !IsAbsoluteDocumentRoot(request.ContainingBlock);

    /// <summary>Places the boxes that belong to a whole set of columns, not to the content of one.</summary>
    private void AppendColumnsPositionedVisuals(IElement columns, HtmlRenderBoxStyle style, double boxWidth, double boxHeight, PositionedPaintBand band,
        ICollection<HtmlRenderVisual> visuals, ICollection<HtmlCssRunningStringAssignment> runningStringAssignments) {
        IElement? previous = _paintedColumns;
        _paintedColumns = columns;
        double height = Math.Max(0.01D, boxHeight - style.BorderTopWidth - style.BorderBottomWidth);
        double top = style.MarginTop + style.BorderTopWidth;
        StartBelowLegend(style, ref height, ref top);
        try {
            AppendLocalPositionedVisuals(columns, Math.Max(1D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
                height, style.MarginLeft + style.BorderLeftWidth, top, band, visuals, runningStringAssignments);
        } finally {
            _paintedColumns = previous;
        }
    }

    private static bool KeepsStaticTop(PositionedElementRequest request) => IsAutoInset(request.Style.Top) && IsAutoInset(request.Style.Bottom);

    private IEnumerable<HtmlRenderVisual> CreatePositionedAnchors(PositionedElementRequest request, PositionedLayer layer,
        double width, double height, double x, double y, bool isRoot = false) {
        if (request.Anchor is not { } anchor || !anchor.Width.Equals(width) || !anchor.Height.Equals(height)) {
            string key = "positioned-box:" + _positionedAnchors.Count.ToString(System.Globalization.CultureInfo.InvariantCulture);
            request.Anchor = anchor = new PositionedAnchor(request, key, width, height, isRoot);
            _positionedAnchors.Add(key, anchor);
            _positionedAnchors.Add(key + EndAnchorSuffix, anchor);
        }
        bool isStatic = !isRoot && KeepsStaticTop(request);
        yield return CreateMarker(anchor.Key, isStatic ? y + layer.Y : y);
        // The end of the containing block belongs to the page that holds its last content.
        if (!isRoot && !isStatic && UsesContainingHeight(request)) yield return CreateMarker(anchor.Key + EndAnchorSuffix, y + height - 0.001D);

        HtmlRenderVisual CreateMarker(string source, double top) => new HtmlRenderLogicalTextGroup(string.Empty, x, top, 0.01D, 0.01D,
            Array.Empty<HtmlRenderVisual>(), 0, source, isFlowAnchor: true).IdentifyOutOfFlowPaint();
    }

    /// <summary>The undivided paint of the box that a marker stands for.</summary>
    private bool TryGetPositionedAnchorPaint(HtmlRenderVisual marker, out IReadOnlyList<HtmlRenderVisual> paint) {
        paint = Array.Empty<HtmlRenderVisual>();
        if (marker is not HtmlRenderLogicalTextGroup { IsFlowAnchor: true } || marker.Source is not { } source
            || !_positionedAnchors.TryGetValue(source, out PositionedAnchor? anchor) || anchor.Key != source) return false;
        PositionedLayer layer = anchor.Request.Resolve(this, anchor.Width, anchor.Height);
        double y = marker.Y + (!anchor.IsRoot && KeepsStaticTop(anchor.Request) ? 0D : layer.Y);
        paint = layer.Block.Visuals.Select(visual => visual.Translate(marker.X + layer.X, y, visual.PaintOrder)).ToArray();
        return true;
    }

    private const string EndAnchorSuffix = ":end";

    private bool UsesContainingHeight(PositionedElementRequest request) => !IsAutoInset(request.Style.Bottom)
        || request.Style.Top.IndexOf('%') >= 0
        || _styleResolver.UsesPositionedPercentageHeight(request.Element, request.Style);

    /// <summary>
    /// The last footer of a table takes the place of its source, together with the markers at the lower edges of the boxes around the table.
    /// </summary>
    private void AppendAnchorsBelowFooter(HtmlRenderFlowBlock block, HtmlRenderTrailingGroup footer, List<HtmlRenderVisual> target, double y) {
        if (_positionedAnchors.Count == 0) return;
        const double reach = 0.002D;
        _slicesOnlyAnchors = true;
        try {
            foreach (HtmlRenderVisual visual in SliceBlockVisuals(block, footer.SourceEndsAt - reach, footer.SourceEndsAt))
                target.Add(visual.Translate(0D, y - reach, target.Count));
        } finally {
            _slicesOnlyAnchors = false;
        }
    }

    private void PlacePositionedBoxes(List<HtmlRenderPage> pages, IReadOnlyList<HtmlRenderFlowBlock> blocks) {
        if (_positionedAnchors.Count > 0) new PositionedPagePlacement(this, pages, blocks).Place();
    }

    private readonly record struct RootFlowFragment(int Block, double Start, double End, int Page, double Y);

    private sealed record PositionedAnchor(PositionedElementRequest Request, string Key, double Width, double Height, bool IsRoot);

    private sealed class PositionedPagePlacement {
        private const double Epsilon = 0.0001D;
        private readonly HtmlRenderLayoutEngine _engine;
        private readonly List<HtmlRenderPage> _pages;
        private readonly IReadOnlyList<HtmlRenderFlowBlock> _blocks;
        private readonly List<PageWindow> _windows = new();
        private readonly List<List<HtmlRenderVisual>> _scenes = new();
        private readonly Dictionary<PositionedElementRequest, List<double>> _ends = new();
        private readonly Dictionary<HtmlRenderVisual, bool> _holdsAnchors = new();
        private readonly HashSet<HtmlRenderVisual> _ownedText = new();
        private List<(int Page, HtmlRenderClipGroup Clip)>? _clips;
        private readonly HashSet<string> _assignedAnchors = new(StringComparer.Ordinal);
        private readonly Dictionary<PositionedElementRequest, string> _placedAnchors = new();
        private bool _assignsRunningStrings;
        private int _materialized;

        internal PositionedPagePlacement(HtmlRenderLayoutEngine engine, List<HtmlRenderPage> pages, IReadOnlyList<HtmlRenderFlowBlock> blocks) {
            _engine = engine;
            _pages = pages;
            _blocks = blocks;
            foreach (HtmlRenderPage page in pages) {
                // The placement finds the visuals of its first walk again in its second.
                HtmlRenderVisual.UnpackRows(page.Scene);
                _scenes.Add(new List<HtmlRenderVisual>());
            }
        }

        internal void Place() {
            int flowPages = _pages.Count;
            for (int page = 0; page < flowPages; page++) {
                foreach (HtmlRenderVisual visual in _pages[page].Scene) CollectEnds(visual, page);
            }
            for (int page = 0; page < flowPages; page++) {
                foreach (HtmlRenderVisual visual in _pages[page].Scene) {
                    if (!HoldsAnchors(visual)) {
                        _scenes[page].Add(visual);
                        continue;
                    }
                    foreach (KeyValuePair<int, List<HtmlRenderVisual>> part in Route(visual, page)) Scene(part.Key).AddRange(part.Value);
                }
            }
            while (_pages.Count < _scenes.Count) {
                PageWindow window = Window(_pages.Count);
                _engine.ChargeLayoutOperation("positioned box pages");
                _engine.SetActivePageGeometry(window.Geometry);
                _engine.ValidateSurface(window.Geometry.Width, window.Geometry.Height);
                Assignments(_pages.Count);
                _engine.CommitPage(_pages, _engine.CreatePageVisuals(window.Geometry.Width, window.Geometry.Height, window.Geometry), window.Geometry, window.Name);
                // The boxes have a list for this page already. The fixed boxes on the page add theirs.
                List<HtmlCssRunningStringAssignment> committed = _engine._pageRunningStringAssignments[_engine._pageRunningStringAssignments.Count - 1];
                _engine._pageRunningStringAssignments.RemoveAt(_engine._pageRunningStringAssignments.Count - 1);
                Assignments(_pages.Count - 1).AddRange(committed);
                _scenes[_pages.Count - 1].InsertRange(0, _pages[_pages.Count - 1].Scene);
            }
            for (int page = 0; page < _pages.Count; page++) _pages[page] = _pages[page].WithScene(_scenes[page]);
            if (_assignsRunningStrings) AssignRunningStrings();
        }

        /// <summary>Gives every page the running strings again, with those of the boxes that it shows.</summary>
        private void AssignRunningStrings() {
            Dictionary<string, string> values = _engine._runningStringValues;
            values.Clear();
            for (int page = 0; page < _pages.Count; page++) {
                var context = new HtmlCssRunningStringPageContext(values);
                foreach (HtmlCssRunningStringAssignment assignment in Assignments(page).OrderBy(item => item.OrderOffset)) {
                    _engine.ChargeLayoutOperation("positioned box running strings");
                    context.Assign(assignment, values);
                }
                _pages[page] = _pages[page].WithRunningStrings(context);
            }
            // Pages that are added later start with the values of the last page.
            _engine._currentRunningStringPage = new HtmlCssRunningStringPageContext(values);
        }

        private List<HtmlCssRunningStringAssignment> Assignments(int page) {
            while (_engine._pageRunningStringAssignments.Count <= page) _engine._pageRunningStringAssignments.Add(new());
            return _engine._pageRunningStringAssignments[page];
        }

        private void Assign(int page, HtmlCssRunningStringAssignment assignment, double y) {
            _assignsRunningStrings = true;
            Assignments(page).Add(assignment.Translate(y));
        }

        private List<HtmlRenderVisual> Scene(int page) {
            while (_scenes.Count <= page) _scenes.Add(new List<HtmlRenderVisual>());
            return _scenes[page];
        }

        private static bool IsAnchor(HtmlRenderVisual visual) => visual is HtmlRenderLogicalTextGroup { IsFlowAnchor: true };

        private bool TryGetAnchor(HtmlRenderVisual visual, out PositionedAnchor anchor) {
            anchor = null!;
            return IsAnchor(visual) && visual.Source != null && _engine._positionedAnchors.TryGetValue(visual.Source, out anchor!);
        }

        private bool HoldsAnchors(HtmlRenderVisual visual) {
            if (IsAnchor(visual)) return TryGetAnchor(visual, out _);
            if (visual.PaintChildren is not { Count: > 0 } children) return false;
            if (_holdsAnchors.TryGetValue(visual, out bool holds)) return holds;
            _engine.ChargeLayoutOperation("positioned box markers");
            foreach (HtmlRenderVisual child in children) holds |= HoldsAnchors(child);
            _holdsAnchors.Add(visual, holds);
            return holds;
        }

        private void CollectEnds(HtmlRenderVisual visual, int page) {
            if (!HoldsAnchors(visual)) return;
            if (TryGetAnchor(visual, out PositionedAnchor anchor)) {
                if (!visual.Source!.EndsWith(EndAnchorSuffix, StringComparison.Ordinal)) return;
                if (!_ends.TryGetValue(anchor.Request, out List<double>? ends)) _ends.Add(anchor.Request, ends = new());
                ends.Add(Flow(page, visual.Y + 0.001D));
                return;
            }
            foreach (HtmlRenderVisual child in visual.PaintChildren!) CollectEnds(child, page);
        }

        /// <summary>Replaces the markers in a visual with their boxes. The groups around a marker continue with its box on every page that it reaches.</summary>
        private Dictionary<int, List<HtmlRenderVisual>> Route(HtmlRenderVisual visual, int page) {
            _engine.CheckCancellation();
            _engine.ChargeLayoutOperation("positioned box routing");
            if (!HoldsAnchors(visual)) return new() { [page] = new() { visual } };
            if (TryGetAnchor(visual, out PositionedAnchor anchor)) {
                return visual.Source!.EndsWith(EndAnchorSuffix, StringComparison.Ordinal) ? new() : PlaceBox(anchor, visual, page);
            }
            var parts = new SortedDictionary<int, List<HtmlRenderVisual>>();
            foreach (HtmlRenderVisual child in visual.PaintChildren!) {
                foreach (KeyValuePair<int, List<HtmlRenderVisual>> part in Route(child, page)) {
                    if (!parts.TryGetValue(part.Key, out List<HtmlRenderVisual>? group)) parts.Add(part.Key, group = new());
                    group.AddRange(part.Value);
                }
            }
            var routed = new Dictionary<int, List<HtmlRenderVisual>>();
            foreach (KeyValuePair<int, List<HtmlRenderVisual>> part in parts) {
                double dx = 0D, dy = 0D;
                if (part.Key != page && visual is not HtmlRenderClipGroup { IsViewportOverflow: true }) {
                    dx = Window(part.Key).Geometry.Margins.Left - Window(page).Geometry.Margins.Left;
                    dy = OffsetY(page, part.Key);
                    if (visual is HtmlRenderClipGroup { ClipVertical: true } clip) {
                        dy += ClipShift(clip, page, part.Key, dy);
                        // Nothing shows on the pages below the clip, so it needs none of them.
                        if (clip.ClipY + clip.ClipHeight + dy <= Window(part.Key).Top + Epsilon) continue;
                    }
                }
                Count();
                bool ownsText = visual is not HtmlRenderLogicalTextGroup || _ownedText.Add(visual);
                HtmlRenderVisual projected = visual.ProjectPaintChildren(part.Value, dx, dy, visual.PaintOrder, ownsText);
                if (part.Key != page && projected is HtmlRenderEffectGroup { TransformedBox: { } box } effect) projected = TransformOnPage(effect, box, part.Key);
                routed.Add(part.Key, new() { projected });
            }
            return routed;
        }

        /// <summary>Every page transforms its own part of a box, so the part below the end of the box starts at the top of its page.</summary>
        private HtmlRenderVisual TransformOnPage(HtmlRenderEffectGroup group, HtmlRenderTransformedBox box, int page) {
            if (group.Transform.M11 == 1D && group.Transform.M22 == 1D && group.Transform.M12 == 0D && group.Transform.M21 == 0D) return group;
            box = box with { Y = Window(page).Top };
            return group.CopyStackingContextTo(new HtmlRenderEffectGroup(group.X, group.Y, group.Width, group.Height, box.Resolve(box.X, box.Y, box.Height).Transform,
                group.Opacity, group.Visuals, group.PaintOrder, group.Source, group.LayoutY, group.Effects).WithTransformedBox(box));
        }

        /// <summary>The box around a clip can lose room at the page ends, so its own part on the other page says where the clip lies there.</summary>
        private double ClipShift(HtmlRenderClipGroup clip, int page, int target, double dy) {
            if (target >= _pages.Count) return 0D;
            if (_clips == null) {
                _clips = new();
                for (int index = 0; index < _pages.Count; index++) foreach (HtmlRenderVisual visual in _pages[index].Scene) Collect(visual, index);
            }
            double left = clip.ClipX - Window(page).Geometry.Margins.Left;
            foreach ((int index, HtmlRenderClipGroup other) in _clips) {
                if (index == target && other.Source == clip.Source && other.ClipHeight.Equals(clip.ClipHeight) && other.ClipWidth.Equals(clip.ClipWidth)
                    && Math.Abs(other.ClipX - Window(target).Geometry.Margins.Left - left) <= Epsilon
                    && other.ClipY < Window(target).Top - Epsilon) return other.ClipY - clip.ClipY - dy;
            }
            return 0D;

            void Collect(HtmlRenderVisual visual, int index) {
                _engine.ChargeLayoutOperation("positioned box clips");
                if (visual is HtmlRenderClipGroup { ClipVertical: true } group) _clips!.Add((index, group));
                if (visual.PaintChildren is { } children) foreach (HtmlRenderVisual child in children) Collect(child, index);
            }
        }

        private Dictionary<int, List<HtmlRenderVisual>> PlaceBox(PositionedAnchor anchor, HtmlRenderVisual marker, int markerPage) {
            var result = new Dictionary<int, List<HtmlRenderVisual>>();
            PositionedElementRequest request = anchor.Request;
            // The rest of a containing block that a page of another width lays out again keeps the box where it started.
            if (!_placedAnchors.TryGetValue(request, out string? placedKey)) _placedAnchors.Add(request, anchor.Key);
            else if (placedKey != anchor.Key && !_engine.IsInRepeatedTableGroup(request.ContainingBlock)) return result;
            double origin = Flow(markerPage, marker.Y), height = anchor.Height;
            if (_ends.TryGetValue(anchor.Request, out List<double>? ends)) {
                foreach (double end in ends) {
                    if (end < origin) continue;
                    // Between its pages the containing block can be taller than its unbroken layout.
                    if (Math.Abs(end - origin - height) > 0.01D) height = end - origin;
                    break;
                }
            }
            _engine.SetActivePageGeometry(Window(markerPage).Geometry);
            PositionedLayer layer = request.Resolve(_engine, anchor.Width, height);
            if (anchor.IsRoot && IsWhollyBeforePagedArea(layer)) return result;
            double start = !KeepsStaticTop(request) ? origin + layer.Y : anchor.IsRoot ? RootFlowPosition(layer.Y) : origin;
            double x = marker.X + layer.X;
            if (IsBelowLastPage(start)) {
                _engine._diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.PositioningModeUnsupported,
                    "A positioned box lies below the last page that the page limit allows and was left out.",
                    OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(request.Element), "maxPages=" + _engine._options.MaxPages);
                return result;
            }
            int page = Find(start);
            // A header that repeats on every page assigns its running strings once.
            bool assigns = _assignedAnchors.Add(anchor.Key);
            foreach ((int index, IReadOnlyList<HtmlRenderVisual> visuals, double y) in Divide(request, layer, anchor.Width, height, start, page, x, assigns)) {
                double left = x + Window(index).Geometry.Margins.Left - Window(markerPage).Geometry.Margins.Left;
                var placed = new List<HtmlRenderVisual>(visuals.Count);
                foreach (HtmlRenderVisual visual in visuals) {
                    Count();
                    placed.Add(visual.Translate(left, y, marker.PaintOrder).IdentifyOutOfFlowPaint());
                }
                if (placed.Count > 0) result.Add(index, placed);
            }
            // The box can contain markers itself.
            foreach (KeyValuePair<int, List<HtmlRenderVisual>> part in result) foreach (HtmlRenderVisual visual in part.Value) CollectEnds(visual, part.Key);
            var complete = new Dictionary<int, List<HtmlRenderVisual>>();
            foreach (KeyValuePair<int, List<HtmlRenderVisual>> part in result) {
                foreach (HtmlRenderVisual visual in part.Value) {
                    foreach (KeyValuePair<int, List<HtmlRenderVisual>> inner in Route(visual, part.Key)) {
                        if (!complete.TryGetValue(inner.Key, out List<HtmlRenderVisual>? target)) complete.Add(inner.Key, target = new());
                        target.AddRange(inner.Value);
                    }
                }
            }
            return complete;
        }

        private IEnumerable<(int Page, IReadOnlyList<HtmlRenderVisual> Visuals, double Y)> Divide(PositionedElementRequest request, PositionedLayer layer,
            double width, double height, double start, int page, double x, bool assigns) {
            PageWindow window = Window(page);
            double y = window.Top + start - window.Start;
            var source = new FlexItem(request.Element, layer.Style, 0);
            HtmlRenderFlowBlock Layout(PagedFloatBoundary? boundary) =>
                _engine.LayoutPositionedElement(request, width, height, pageBoundary: boundary, usedStyle: source.Style).Block;
            HtmlRenderFlowBlock block = layer.IgnoresPageBreaks ? Layout(null) : layer.Block;
            HtmlRenderFlowBlock paged = _engine.PageParallelItem(block);
            // A box that is moved out of the page to the left stays hidden and needs no pages.
            if (paged.Height <= window.End - start + Epsilon && !HasInteriorPageBreak(paged)
                || x + Math.Max(block.Width, MaximumScrollRight(block.Visuals)) <= 0D) {
                if (assigns) foreach (HtmlCssRunningStringAssignment assignment in block.RunningStringAssignments) Assign(page, assignment, y);
                return new[] { (page, block.Visuals, y) };
            }
            var pages = new ParallelPages(_engine, new ParallelRegionContext(window.End - start, page + 1, window.Geometry, window.Name, CanMove: false) {
                PageNames = number => Window(number - 1).Name
            });
            _engine._parallelRelayoutOwner = request.Element;
            var item = new ParallelItem(source, block, paged, 0, 1, 0D, Layout);
            if (_engine.DivideParallelItem(item, 0D, pages) is not { } divided) {
                var slices = new List<(int, IReadOnlyList<HtmlRenderVisual>, double)>();
                double offset = 0D;
                for (int index = page; offset < paged.Height - Epsilon; index++) {
                    double end = Math.Max(offset, Window(index).End - start);
                    double top = Window(index).Top + Math.Max(start + offset, Window(index).Start) - Window(index).Start;
                    slices.Add((index, _engine.SliceBlockVisuals(paged, offset, end), top));
                    if (assigns) foreach (HtmlCssRunningStringAssignment assignment in paged.RunningStringAssignments)
                        if ((assignment.Offset >= offset - Epsilon || offset <= 0D) && (assignment.Offset < end - Epsilon || end >= paged.Height - Epsilon)) Assign(index, assignment, top - offset);
                    offset = end;
                }
                return slices;
            }
            divided.ReportLosses(_engine);
            if (assigns) foreach (HtmlCssRunningStringAssignment assignment in divided.Block.RunningStringAssignments) {
                ParallelPage holder = divided.Pages.LastOrDefault(part => part.Page.Start <= assignment.Offset + Epsilon).Page ?? divided.Pages[0].Page;
                Assign(holder.Number - 1, assignment, Window(holder.Number - 1).Top - holder.Start);
            }
            return divided.Pages.Select((part, index) => {
                int end = index + 1 < divided.Pages.Count ? divided.Pages[index + 1].First : divided.Block.Visuals.Count;
                return (part.Page.Number - 1, (IReadOnlyList<HtmlRenderVisual>)divided.Block.Visuals.Skip(part.First).Take(end - part.First).ToArray(),
                    Window(part.Page.Number - 1).Top - part.Page.Start);
            }).ToArray();
        }

        /// <summary>The place that the pages gave to a position in the unbroken flow of the document.</summary>
        private double RootFlowPosition(double y) {
            double top = 0D;
            for (int index = 0; index < _blocks.Count; index++) {
                double advance = _blocks[index].NormalFlowAdvance;
                if (y > top + advance + Epsilon && index < _blocks.Count - 1) {
                    top += advance;
                    continue;
                }
                RootFlowFragment[] fragments = _engine._rootFlowFragments.Where(fragment => fragment.Block == index).ToArray();
                if (fragments.Length == 0) break;
                RootFlowFragment last = fragments[fragments.Length - 1];
                if (y >= top + advance - Epsilon) return Flow(last.Page, last.Y + last.End - last.Start) + Math.Max(0D, y - top - advance);
                foreach (RootFlowFragment fragment in fragments) if (y - top < fragment.End - Epsilon) return Flow(fragment.Page, fragment.Y + y - top - fragment.Start);
                return Flow(last.Page, last.Y + last.End - last.Start);
            }
            return y;
        }

        /// <summary>The distance of a place on a page from the start of the first page, without the page margins between.</summary>
        private double Flow(int page, double y) => Window(page).Start + y - Window(page).Top;

        private double OffsetY(int page, int target) => Window(page).Start - Window(target).Start + Window(target).Top - Window(page).Top;

        private bool IsBelowLastPage(double position) {
            for (int page = 0; page < _engine._options.MaxPages; page++) if (Window(page).End > position + Epsilon) return false;
            return true;
        }

        private int Find(double position) {
            int page = 0;
            while (Window(page).End <= position + Epsilon) page++;
            return page;
        }

        private PageWindow Window(int page) {
            while (_windows.Count <= page) {
                int number = _windows.Count + 1;
                string? name = _pages[Math.Min(number, _pages.Count) - 1].PageName;
                HtmlCssPageGeometry geometry = _engine._pageRules.ResolveGeometry(number, name, _engine._options);
                double start = _windows.Count == 0 ? 0D : _windows[_windows.Count - 1].End;
                _windows.Add(new PageWindow(start, Math.Max(1D, _engine.ResolvePageBodyContentHeight(number, geometry)),
                    _engine.ResolvePageBodyTop(number, geometry), geometry, name));
            }
            return _windows[page];
        }

        private void Count() {
            if (++_materialized > _engine._options.MaxProjectedVisuals) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxProjectedVisuals", _engine._options.MaxProjectedVisuals,
                    message: "HTML positioned boxes exceeded MaxProjectedVisuals " + _engine._options.MaxProjectedVisuals + ".");
            }
        }

        private sealed record PageWindow(double Start, double Height, double Top, HtmlCssPageGeometry Geometry, string? Name) {
            internal double End => Start + Height;
        }
    }
}
