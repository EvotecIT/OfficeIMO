using System.Runtime.CompilerServices;
using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Boxes that pages and columns paint again for each part, in the current layout pass.
    private readonly List<HtmlRenderBoxDecoration> _boxDecorations = new();
    private readonly ConditionalWeakTable<HtmlRenderFlowBlock, DividedBoxes> _dividedBoxes = new();
    private bool _hasRepeatedTableGroups;
    private bool _paintsBoxPart;
    private bool _paintsContinuedPart;
    private BoxDivision? _boxDivision;

    /// <summary>
    /// Paints a box that pages or columns can divide. Its decoration is retained where a part needs more than a cut of the
    /// whole: cloned boxes, boxes beside repeated table groups, and boxes whose paint cannot simply continue to the page end.
    /// </summary>
    private void AddDividedBoxPaint(List<HtmlRenderVisual> visuals, HtmlRenderBoxStyle style,
        double x, double y, double width, double height, IElement element) {
        AddDividedBoxPaintCore(visuals, style, x, y, width, height, element);
        if (style.Legend != null && !_paintsBoxPart) AddFieldsetLegend(visuals, style.Legend, x, y);
    }

    private void AddDividedBoxPaintCore(List<HtmlRenderVisual> visuals, HtmlRenderBoxStyle style,
        double x, double y, double width, double height, IElement element) {
        int start = visuals.Count;
        bool clone = style.BoxDecorationBreak == "clone";
        HtmlRenderBoxStyle? continued = null;
        if (clone && style.Legend != null) {
            continued = style.Clone();
            continued.PaddingTop = AuthoredPaddingTop(style);
            continued.Legend = null;
        }
        bool divides = (clone || _options.Mode == HtmlRenderMode.Paged) && !_paintsBoxPart && width > 0.0001D && height > 0.0001D
            && (clone || _hasRepeatedTableGroups || !style.ExplicitHeight.HasValue && style.Position == "static"
                && (style.BorderRadius != "0" || style.BoxShadowLayerCount > 0 || style.HasDeclaredBackgroundImage
                    || style.Opacity < 1D || style.ClipPath != "none"));
        if (divides) visuals.Add(new HtmlRenderLayoutBox(x, y, width, height, start, HtmlRenderStyleResolver.DescribeSource(element)));
        int reported = _diagnostics.Count;
        AddBoxPaint(visuals, style, x, y, width, height, element);
        if (!divides) return;
        if (!clone && !visuals.Skip(start + 1).Any(visual => visual is not HtmlRenderLayoutBox)) {
            visuals.RemoveAt(start);
            return;
        }
        var decoration = new HtmlRenderBoxDecoration((partX, partY, partWidth, partHeight) => {
            var part = new List<HtmlRenderVisual>();
            AddBoxPaint(part, _paintsContinuedPart && continued != null ? continued : style, partX, partY, partWidth, partHeight, element);
            return part;
        }, clone, clone ? style.BorderTopWidth + AuthoredPaddingTop(style) : 0D, clone ? style.BorderBottomWidth + style.PaddingBottom : 0D);
        _diagnostics.RemoveRepeats(reported, decoration.Reported);
        KeepDecoration(visuals, start, HtmlRenderPaintPhase.BlockBackground, decoration);
    }

    /// <summary>Paints the outline of a box, which surrounds each of its parts.</summary>
    private void AddDividedBoxOutlinePaint(List<HtmlRenderVisual> visuals, HtmlRenderBoxStyle style,
        double x, double y, double width, double height, IElement element) {
        int start = visuals.Count;
        AddBoxOutlinePaint(visuals, style, x, y, width, height, element);
        if (_paintsBoxPart || visuals.Count == start || width <= 0.0001D || height <= 0.0001D) return;
        List<HtmlRenderVisual> outline = visuals.GetRange(start, visuals.Count - start);
        visuals.RemoveRange(start, outline.Count);
        visuals.Add(new HtmlRenderLayoutBox(x, y, width, height, start, HtmlRenderStyleResolver.DescribeSource(element)));
        foreach (HtmlRenderVisual visual in outline) visuals.Add(visual.WithPaintOrder(visuals.Count, owned: true));
        KeepDecoration(visuals, start, HtmlRenderPaintPhase.Outline, new HtmlRenderBoxDecoration((partX, partY, partWidth, partHeight) => {
            var part = new List<HtmlRenderVisual>();
            AddBoxOutlinePaint(part, style, partX, partY, partWidth, partHeight, element);
            return part;
        }, clone: true, insetTop: 0D, insetBottom: 0D));
    }

    private void KeepDecoration(List<HtmlRenderVisual> visuals, int start, HtmlRenderPaintPhase phase, HtmlRenderBoxDecoration decoration) {
        _boxDecorations.Add(decoration);
        visuals[start].PaintPhase = phase;
        if (visuals.Count > start + 1) visuals[start].BoxPaintOwner = visuals[start + 1].BoxPaintOwner;
        for (int index = start; index < visuals.Count; index++) {
            // A box that only measures print overflow is not part of the paint.
            if (index == start || visuals[index] is not HtmlRenderLayoutBox) visuals[index].BoxDecoration = decoration;
        }
    }

    private IReadOnlyList<HtmlRenderVisual> PaintBoxPart(HtmlRenderBoxDecoration decoration, double x, double y, double width, double height, bool continues) {
        int reported = _diagnostics.Count;
        bool outer = _paintsBoxPart;
        _paintsBoxPart = true;
        _paintsContinuedPart = continues;
        try {
            return decoration.Paint!(x, y, width, height);
        } finally {
            _paintsBoxPart = outer;
            _paintsContinuedPart = false;
            _diagnostics.RemoveRepeats(reported, decoration.Reported);
        }
    }

    /// <summary>Removes the geometry that only served to divide boxes.</summary>
    private IReadOnlyList<HtmlRenderPage> CompleteBoxDecorations(IReadOnlyList<HtmlRenderPage> pages) {
        if (_boxDecorations.Count == 0) return pages;
        foreach (HtmlRenderBoxDecoration decoration in _boxDecorations) decoration.Release();
        _boxDecorations.Clear();
        // Print fitting and flow placement remove their own layout boxes later.
        return CapturePrintLayoutBoxes || _options.FlowPlacement != null ? pages
            : pages.Select(page => page.WithScene(HtmlRenderScrollableOverflow.RemoveLayoutBoxes(page.Scene, _cancellationToken))).ToArray();
    }

    private void ResetBoxDecorations() {
        foreach (HtmlRenderBoxDecoration decoration in _boxDecorations) decoration.Release();
        _boxDecorations.Clear();
        _hasRepeatedTableGroups = false;
        _boxDivision = null;
    }

    /// <summary>The boxes of a flow that need their decoration painted for each part, or null when it has none.</summary>
    private DividedBoxes? ResolveDividedBoxes(HtmlRenderFlowBlock block) {
        if (_boxDecorations.Count == 0) return null;
        if (!_dividedBoxes.TryGetValue(block, out DividedBoxes? boxes)) {
            var cloned = new List<DividedBox>();
            bool any = false;
            Collect(block.Visuals, null);
            boxes = new DividedBoxes(cloned, any);
            _dividedBoxes.Add(block, boxes);

            void Collect(IReadOnlyList<HtmlRenderVisual> visuals, HtmlRenderOffset[]? pending) {
                for (int index = 0; index < visuals.Count; index++) {
                    HtmlRenderVisual visual = visuals[index];
                    ChargeLayoutOperation("divided box decorations");
                    if (visual is HtmlRenderLayoutBox { BoxDecoration: { } decoration }) {
                        any = true;
                        if (!decoration.Clone || decoration.InsetTop + decoration.InsetBottom <= 0D) continue;
                        double x = visual.X, y = visual.LayoutY;
                        if (pending != null) foreach (HtmlRenderOffset offset in pending) {
                            x += offset.X;
                            if (!offset.PaintOnly) y += offset.Y;
                        }
                        cloned.Add(new DividedBox(x, y, x + visual.Width, y + visual.LayoutHeight, decoration.InsetTop, decoration.InsetBottom));
                        continue;
                    }
                    // Packed rows hold no such boxes, and a moved box is divided where the move has put it.
                    if (visual is HtmlRenderSemanticGroup { HoldsPackedVisuals: true }
                        || visual is HtmlRenderEffectGroup { TransformedBox: null or { DividesBeforeMoving: false } } effect
                            && TryGetVerticalPaintTranslation(effect.Transform, out double moved) && Math.Abs(moved) > 0.0001D) continue;
                    if (visual is HtmlRenderSemanticGroup semantic
                        && semantic.TryGetPendingTranslation(out IReadOnlyList<HtmlRenderVisual> source, out HtmlRenderOffset[] offsets)) {
                        Collect(source, pending == null ? offsets : HtmlRenderOffset.Append(offsets, pending));
                        continue;
                    }
                    HtmlRenderOffset[]? childPending = pending;
                    if (pending != null && visual is not HtmlRenderSemanticGroup && visual.PaintChildren != null) {
                        visual = visual.TranslateThrough(pending, index);
                        childPending = null;
                    }
                    if (GetGroupChildren(visual) is { } children) Collect(children, childPending);
                }
            }
        }
        return boxes.Any ? boxes : null;
    }

    /// <summary>
    /// Paints the part of a box between two source positions. A cloned decoration surrounds the part; a sliced one is that of
    /// the unbroken box, with the room that repeated table groups, cloned edges and the page end add to it.
    /// </summary>
    private void DivideBoxDecoration(HtmlRenderLayoutBox box, BoxDivision division, List<HtmlRenderVisual> fragment) {
        HtmlRenderBoxDecoration decoration = box.BoxDecoration!;
        division.Divided.Add(decoration);
        double sourceTop = box.LayoutY - division.Start, sourceBottom = sourceTop + box.LayoutHeight;
        (double top, double bottom) = division.PartOf(box.X, box.LayoutY, box.X + box.Width, box.LayoutY + box.LayoutHeight);
        if (bottom <= top + 0.0001D) return;
        division.Cover(top, bottom);
        bool startsHere = sourceTop >= -0.0001D, endsHere = box.LayoutY + box.LayoutHeight <= division.End + 0.0001D;
        // Without room for its edges, a part of a cloned box continues at the break like that of a sliced one.
        bool hasEdges = decoration.InsetTop + decoration.InsetBottom > 0D;
        bool cutsTop = !startsHere && (!decoration.Clone || hasEdges && !division.EdgesAbove);
        bool cutsBottom = !endsHere && (!decoration.Clone || hasEdges && !division.EdgesBelow);
        double y = cutsTop ? top + sourceTop : top;
        double height = (cutsBottom ? bottom + sourceBottom - (division.End - division.Start) : bottom) - y;
        bool continues = decoration.Continues || !startsHere;
        HtmlRenderBoxDecoration part = division.RetainsParts ? decoration.ForPart(continues) : decoration;
        double painted = box.Y - box.LayoutY;
        int first = fragment.Count;
        if (division.RetainsParts) {
            _boxDecorations.Add(part);
            fragment.Add(new HtmlRenderLayoutBox(box.X, top + painted, box.Width, bottom - top, first, box.Source, top));
        }
        foreach (HtmlRenderVisual visual in PaintBoxPart(decoration, box.X, y, box.Width, height, continues)) {
            // The box that measures print overflow is divided on its own.
            if (visual is HtmlRenderLayoutBox) continue;
            HtmlRenderVisual placed = visual;
            if (cutsTop || cutsBottom) {
                double visibleTop = cutsTop ? Math.Max(top, visual.Y) : visual.Y;
                double visibleBottom = cutsBottom ? Math.Min(bottom, visual.Y + visual.Height) : visual.Y + visual.Height;
                if (visibleBottom <= visibleTop + 0.0001D) continue;
                if (visibleTop > visual.Y + 0.0001D || visibleBottom < visual.Y + visual.Height - 0.0001D)
                    placed = CreateVerticallyClippedVisualFragment(visual, 0D, visibleTop, visibleBottom, fragment.Count);
            }
            fragment.Add(painted == 0D ? placed.Translate(0D, 0D, fragment.Count) : placed.TranslatePaint(0D, painted, fragment.Count));
        }
        for (int index = first; index < fragment.Count; index++) {
            box.CopyStackingContextTo(fragment[index]);
            fragment[index].BoxDecoration = division.RetainsParts ? part : null;
        }
    }

    private readonly record struct DividedBox(double Left, double Top, double Right, double Bottom, double InsetTop, double InsetBottom) {
        internal bool Contains(double left, double top, double right, double bottom) =>
            // Boxes in the same place, such as items of one grid cell, paint their edges in the same room.
            !IsAt(left, top, right, bottom)
            && Top <= top + 0.0001D && Bottom >= bottom - 0.0001D && Left <= left + 0.0001D && Right >= right - 0.0001D;

        private bool IsAt(double left, double top, double right, double bottom) =>
            Math.Abs(Left - left) <= 0.0001D && Math.Abs(Top - top) <= 0.0001D
            && Math.Abs(Right - right) <= 0.0001D && Math.Abs(Bottom - bottom) <= 0.0001D;
    }

    /// <summary>The cloned boxes of a flow, for the room that their repeated edges take at a break.</summary>
    private sealed class DividedBoxes {
        private readonly DividedBox[] _boxes;
        private readonly double[] _maximumBottoms;
        private readonly int _leaves;

        internal DividedBoxes(IEnumerable<DividedBox> cloned, bool any) {
            Any = any;
            // Outer boxes come before the boxes inside them.
            _boxes = cloned.OrderBy(box => box.Top).ThenByDescending(box => box.Bottom).ToArray();
            // A binary tree over the boxes. Each node has the lowest bottom beneath it, so a lookup skips the boxes that have ended.
            _leaves = 1;
            while (_leaves < _boxes.Length) _leaves *= 2;
            _maximumBottoms = new double[_boxes.Length == 0 ? 0 : 2 * _leaves];
            for (int node = _maximumBottoms.Length - 1; node > 0; node--)
                _maximumBottoms[node] = node < _leaves ? Math.Max(_maximumBottoms[2 * node], _maximumBottoms[2 * node + 1])
                    : node - _leaves < _boxes.Length ? _boxes[node - _leaves].Bottom : double.NegativeInfinity;
        }

        internal bool Any { get; }
        internal bool Clones => _boxes.Length > 0;

        /// <summary>The cloned boxes that a break at an offset divides, outer boxes first.</summary>
        internal IReadOnlyList<DividedBox> At(double offset) {
            if (_boxes.Length == 0) return Array.Empty<DividedBox>();
            int low = 0, high = _boxes.Length;
            while (low < high) {
                int middle = low + ((high - low) >> 1);
                if (_boxes[middle].Top < offset - 0.0001D) low = middle + 1;
                else high = middle;
            }
            List<DividedBox>? open = null;
            Visit(1, 0, _leaves);
            return open ?? (IReadOnlyList<DividedBox>)Array.Empty<DividedBox>();

            void Visit(int node, int first, int count) {
                if (first >= low || _maximumBottoms[node] <= offset + 0.0001D) return;
                if (count == 1) {
                    // Content that overflows into the bottom edge of its box leaves only the rest of that edge to paint.
                    DividedBox box = _boxes[first];
                    (open ??= new List<DividedBox>()).Add(box with { InsetBottom = Math.Min(box.InsetBottom, box.Bottom - offset) });
                    return;
                }
                Visit(2 * node, first, count / 2);
                Visit(2 * node + 1, first + count / 2, count / 2);
            }
        }

        internal double Above(double offset) => Depth(At(offset), above: true);
        internal double Below(double offset) => Depth(At(offset), above: false);

        /// <summary>The room for the edges below a break, without end where a box would show its top edge and no content.</summary>
        internal double BelowContent(double offset) {
            IReadOnlyList<DividedBox> open = At(offset);
            foreach (DividedBox box in open) if (offset <= box.Top + box.InsetTop + 0.0001D) return double.PositiveInfinity;
            return Depth(open, above: false);
        }

        /// <summary>The room for the edges of nested boxes. Boxes beside each other share theirs.</summary>
        internal static double Depth(IReadOnlyList<DividedBox> open, bool above) {
            double depth = 0D;
            foreach (DividedBox box in open)
                depth = Math.Max(depth, Around(open, box.Left, box.Top, box.Right, box.Bottom, above) + (above ? box.InsetTop : box.InsetBottom));
            return depth;
        }

        /// <summary>The edges of the boxes that surround a rectangle.</summary>
        internal static double Around(IReadOnlyList<DividedBox> open, double left, double top, double right, double bottom, bool above) {
            double depth = 0D;
            foreach (DividedBox box in open)
                if (box.Contains(left, top, right, bottom)) depth += above ? box.InsetTop : box.InsetBottom;
            return depth;
        }
    }

    /// <summary>One page or column part of a flow, in coordinates where its first source position is zero.</summary>
    private sealed class BoxDivision {
        private readonly IReadOnlyList<DividedBox> _above;
        private readonly IReadOnlyList<DividedBox> _below;
        private readonly double _start;
        private readonly double _areaBottom;

        /// <param name="boxes">The cloned boxes of the flow.</param>
        /// <param name="start">First source position.</param>
        /// <param name="end">Last source position.</param>
        /// <param name="areaEnd">Where the page or column ends, as a source position.</param>
        /// <param name="edgesAbove">Whether the part has room for cloned edges above.</param>
        /// <param name="edgesBelow">Whether the part has room for cloned edges below.</param>
        internal BoxDivision(DividedBoxes? boxes, double start, double end, double areaEnd, bool edgesAbove, bool edgesBelow) {
            _start = Start = start;
            End = end;
            EdgesAbove = edgesAbove;
            EdgesBelow = edgesBelow;
            _areaBottom = Math.Max(end, areaEnd) - start;
            _above = edgesAbove && boxes != null ? boxes.At(start) : Array.Empty<DividedBox>();
            _below = edgesBelow && boxes != null ? boxes.At(end) : Array.Empty<DividedBox>();
        }

        internal double Start { get; }
        internal double End { get; }
        internal bool EdgesAbove { get; }
        internal bool EdgesBelow { get; }
        /// <summary>Column parts stay divisible, because a page can still end within them.</summary>
        internal bool RetainsParts { get; init; }
        internal HashSet<HtmlRenderBoxDecoration> Divided { get; } = new();

        internal HtmlRenderContinuationGroup? Header { get; init; }
        internal string? HeaderOwner { get; init; }
        internal bool PlacedHeader { get; private set; }
        internal HtmlRenderTrailingGroup? Footer { get; init; }
        internal string? FooterOwner { get; init; }
        internal bool PlacedFooter { get; private set; }
        /// <summary>The repeated groups that take room on the page, wherever they are painted.</summary>
        internal HtmlRenderContinuationGroup? PageHeader { get; init; }
        internal HtmlRenderTrailingGroup? PageFooter { get; init; }

        /// <summary>Paint above the first source position, from repeated groups and divided boxes.</summary>
        internal double Above { get; set; }
        /// <summary>Paint below the last source position.</summary>
        internal double Below { get; set; }

        internal void Cover(double top, double bottom) {
            Above = Math.Max(Above, -top);
            Below = Math.Max(Below, bottom - (End - Start));
        }

        private bool IsInHeadedTable(double top, double bottom) => PageHeader != null
            && top >= PageHeader.StartsAfter - 0.0001D && bottom <= PageHeader.EndsAt + 0.0001D;
        private bool IsInFootedTable(double top, double bottom) => PageFooter != null
            && top >= PageFooter.StartsAt - 0.0001D && bottom <= PageFooter.ContentEndsAt + 0.0001D;

        private double EdgesWithinTable(bool above) => DividedBoxes.Depth((above ? _above : _below)
            .Where(box => above ? IsInHeadedTable(box.Top, box.Bottom) : IsInFootedTable(box.Top, box.Bottom)).ToArray(), above);

        /// <summary>Room between the page start and the first source position.</summary>
        private double TotalAbove => (PageHeader?.Height ?? 0D) + DividedBoxes.Depth(_above, above: true);

        /// <summary>Gets where the visible part of a box begins and ends.</summary>
        internal (double Top, double Bottom) PartOf(double left, double top, double right, double bottom) {
            double partTop = top - _start, partBottom = bottom - _start;
            if (top < _start - 0.0001D) {
                partTop = -TotalAbove + DividedBoxes.Around(_above, left, top, right, bottom, above: true)
                    + (IsInHeadedTable(top, bottom) ? PageHeader!.Height : 0D);
            }
            if (bottom > End + 0.0001D) {
                double around = DividedBoxes.Around(_below, left, top, right, bottom, above: false);
                // Rows end above their footer; other boxes continue to the end of the page.
                partBottom = IsInFootedTable(top, bottom)
                    ? End - _start + EdgesWithinTable(above: false)
                        - (around - DividedBoxes.Around(_below.Where(box => !IsInFootedTable(box.Top, box.Bottom)).ToArray(), left, top, right, bottom, above: false))
                    : _areaBottom - around;
            }
            return (partTop, partBottom);
        }

        /// <summary>Adds the repeated groups of a sliced table directly above and below its rows.</summary>
        internal void PlaceRepeatedGroups(HtmlRenderSemanticGroup table, List<HtmlRenderVisual> fragment) {
            if (!PlacedHeader && Header is { } header && table.StructureElementKey == HeaderOwner) {
                double top = -header.Height - EdgesWithinTable(above: true);
                foreach (HtmlRenderVisual visual in header.Visuals) fragment.Add(visual.Translate(0D, top, fragment.Count));
                Above = Math.Max(Above, -top);
                PlacedHeader = true;
            }
            if (!PlacedFooter && Footer is { } footer && table.StructureElementKey == FooterOwner) {
                double top = End - Start + EdgesWithinTable(above: false);
                foreach (HtmlRenderVisual visual in footer.Visuals) fragment.Add(visual.Translate(0D, top, fragment.Count));
                Below = Math.Max(Below, top - (End - Start) + footer.Height);
                PlacedFooter = true;
            }
        }
    }
}
