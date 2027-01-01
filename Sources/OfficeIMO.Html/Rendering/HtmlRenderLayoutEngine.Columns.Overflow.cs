namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Retains descendant overflow facts at their original signed sibling positions.</summary>
    private double AppendColumnChildOverflowFacts(IReadOnlyList<FlowPaintLayer> layers,
        double contentOffsetY, double extent, ICollection<double> offsets,
        ICollection<HtmlRenderBreakRange> safe, ICollection<HtmlRenderAvoidBreakRange> keeps,
        ICollection<HtmlRenderForcedBreak> forced) {
        foreach (FlowPaintLayer layer in layers) {
            if (layer.Block.ColumnOverflowContent is not { } overflow) continue;
            CheckCancellation();
            ChargeLayoutOperation("column descendant overflow metrics");
            ChargeLayoutOperations((long)overflow.BreakOffsets.Count + overflow.SafeBreakRanges.Count
                + overflow.AvoidBreakRanges.Count + overflow.ForcedBreaks.Count,
                "column descendant overflow source constraints");
            extent = Math.Max(extent, contentOffsetY + layer.Y + overflow.Height);
            foreach (double offset in overflow.BreakOffsets) offsets.Add(layer.Y + offset);
            foreach (HtmlRenderBreakRange range in overflow.SafeBreakRanges) safe.Add(range.Translate(layer.Y));
            foreach (HtmlRenderAvoidBreakRange range in overflow.AvoidBreakRanges)
                if (range.End > layer.Block.PagedPaintExtent + 0.0001D) keeps.Add(range.Translate(layer.Y));
            foreach (HtmlRenderForcedBreak item in overflow.ForcedBreaks)
                if (item.Offset > layer.Block.PagedPaintExtent + 0.0001D) forced.Add(item.Translate(layer.Y));
        }
        return extent;
    }

    /// <summary>
    /// Reuses column fragmentation for a finite box's visible contents without
    /// consuming the space in which following normal-flow siblings are placed.
    /// </summary>
    private MultiColumnPlan ProjectMultiColumnPaintOverflow(MultiColumnPlan plan, double targetHeight,
        ColumnPageBands? pageBands, bool insideBox = false) {
        var painted = new List<MultiColumnFragment>();
        var projected = new HashSet<HtmlRenderFlowBlock>();
        bool changed = false;
        foreach (MultiColumnFragment fragment in plan.Fragments) {
            CheckCancellation();
            ChargeLayoutOperation("column visible overflow projection");
            if (projected.Contains(fragment.Block)) continue;
            HtmlRenderFlowBlock? overflow = fragment.Start <= 0.0001D && fragment.Block.ColumnOverflowContent is { } content
                && content.Height > fragment.Block.Height + 0.0001D ? content : null;
            if (overflow == null && !_hasColumnBoxes) {
                painted.Add(fragment);
                continue;
            }
            HtmlRenderFlowBlock source = overflow ?? fragment.Block;
            IReadOnlyList<ColumnPaintRun> runs = ResolveColumnPaintRuns(source, insideBox);
            MultiColumnFragment[] parts = Array.Empty<MultiColumnFragment>();
            var boxes = new Dictionary<ColumnPaintRun, MultiColumnPlan>();
            if (runs.Any(run => run.Box != null)) {
                parts = plan.Fragments.Where(item => ReferenceEquals(item.Block, fragment.Block)).ToArray();
                bool stays = overflow == null;
                foreach (ColumnPaintRun run in runs) {
                    if (run.Box == null) continue;
                    MultiColumnPlan box = PlanColumnBox(run, parts, targetHeight, _options.MaxColumns, throwOnLimit: true, pageBands, plan.Notes, plan.Floats);
                    boxes.Add(run, box);
                    stays &= StaysInFragment(run, box, parts);
                }
                if (stays) boxes.Clear();
            }
            if (overflow == null && boxes.Count == 0) {
                painted.Add(fragment);
                continue;
            }
            IReadOnlyList<MultiColumnFragment> paint = overflow == null ? parts
                : BuildMultiColumnPlan(new[] { overflow }, targetHeight,
                    _options.MaxColumns, throwOnLimit: true, notes: plan.Notes,
                    floats: plan.Floats, pageBands: pageBands,
                    initialColumn: fragment.Column, initialY: fragment.Y).Fragments;
            bool ownsMetrics = true;
            foreach (ColumnPaintRun run in runs) {
                CheckCancellation();
                ChargeLayoutOperation("column overflow paint selection");
                long selectedNodeCount = run.Visuals.Sum(CountColumnOverflowPaintNodes);
                if (run.Box != null) {
                    var key = new object();
                    foreach (MultiColumnFragment item in ProjectMultiColumnPaintOverflow(boxes[run], targetHeight, pageBands, insideBox: true).PaintFragments) {
                        ChargeLayoutOperations(selectedNodeCount, "column positioned paint materialization");
                        painted.Add(item.InBox(key, run.X));
                    }
                } else if (run.Positioned) {
                    // The containing box's positioned paint does not join
                    // the normal contents' independent column continuation.
                    ChargeLayoutOperations(selectedNodeCount, "column positioned paint materialization");
                    HtmlRenderFlowBlock retained = new(fragment.Block.Width, fragment.Block.Height,
                        run.Visuals, HtmlPageBreakTarget.None, HtmlPageBreakTarget.None,
                        avoidBreakInside: false, source: fragment.Block.Source);
                    painted.Add(new MultiColumnFragment(retained, 0D, retained.Height,
                        fragment.Column, fragment.Y, carriesSourceFlow: false));
                } else AddContent(run.Visuals, selectedNodeCount);
            }
            // The boxes alone do not say where the block can be divided.
            if (ownsMetrics) AddContent(Array.Empty<HtmlRenderVisual>(), 1);
            projected.Add(fragment.Block);
            changed = true;

            void AddContent(IReadOnlyList<HtmlRenderVisual> visuals, long nodes) {
                HtmlRenderFlowBlock selected = source.WithVisuals(visuals);
                foreach (MultiColumnFragment item in paint) {
                    CheckCancellation();
                    ChargeLayoutOperations(nodes, "column overflow selected materialization");
                    painted.Add(new MultiColumnFragment(selected, item.Start, item.End,
                        item.Column, item.Y, carriesSourceFlow: ownsMetrics,
                        backgroundWindowEnd: item.BackgroundWindowEnd, repeatsEdges: item.RepeatsEdges) { Repeats = ownsMetrics ? item.Repeats : null });
                }
                ownsMetrics = false;
            }
        }
        return !changed ? plan : new MultiColumnPlan(plan.Fragments, plan.ColumnCount,
            plan.UsedHeight, plan.RuleBands, plan.BalanceExtent, painted, plan.Notes, plan.Floats);
    }

    /// <summary>The blocks with a positioned box that continues below them, with its end in the flow of the columns.</summary>
    private IReadOnlyList<(HtmlRenderFlowBlock Block, double Extent)> ResolveContinuedColumnBoxes(IReadOnlyList<HtmlRenderFlowBlock> blocks) {
        List<(HtmlRenderFlowBlock, double)>? found = null;
        double top = 0D;
        foreach (HtmlRenderFlowBlock block in blocks) {
            if (block.ColumnOverflowContent != null
                && ResolveColumnStaticPositionPaintExtent(block.Visuals) is var extent && extent > block.Height + 0.0001D)
                (found ??= new()).Add((block, top + extent));
            top += block.Height;
        }
        return found ?? (IReadOnlyList<(HtmlRenderFlowBlock, double)>)Array.Empty<(HtmlRenderFlowBlock, double)>();
    }

    /// <summary>Whether columns of a height also hold the positioned boxes that continue below their blocks.</summary>
    private bool FitsContinuedColumnBoxes(MultiColumnPlan plan, IReadOnlyList<(HtmlRenderFlowBlock Block, double Extent)> boxes, double height,
        int columns, ColumnPageBands? pageBands) {
        if (boxes.Count == 0) return true;
        ILookup<HtmlRenderFlowBlock, MultiColumnFragment> parts = plan.Fragments.ToLookup(fragment => fragment.Block);
        foreach ((HtmlRenderFlowBlock block, _) in boxes) {
            // The box takes no more than the rows and lines beside it, which need their whole height.
            MultiColumnFragment[] fragments = parts[block].ToArray();
            if (fragments.Length == 0) continue;
            ColumnPaintRun[] runs = ResolveColumnPaintRuns(block.ColumnOverflowContent!, insideBox: false).Where(run => run.Box != null && run.Follows).ToArray();
            foreach (ColumnPaintRun run in runs)
                if (PlanColumnBox(run, fragments, height - 0.0001D, columns, throwOnLimit: false, pageBands).ColumnCount > columns) return false;
            if (runs.Length == 0 && BuildMultiColumnPlan(new[] { block.ColumnOverflowContent! }, height - 0.0001D, columns, throwOnLimit: false,
                    pageBands: pageBands, initialColumn: fragments[0].Column, initialY: fragments[0].Y).ColumnCount > columns) return false;
        }
        return true;
    }

    /// <summary>Overlapping source paint permits a cut only when each crossing fragment permits it.</summary>
    private bool IsLegalColumnPaintCut(MultiColumnPlan plan, double offset) {
        if (!plan.HasPaintOverflow) return true;
        foreach (MultiColumnFragment fragment in plan.PaintFragments) {
            CheckCancellation();
            ChargeLayoutOperation("column overflow parallel cut");
            if (!fragment.CarriesSourceFlow) continue;
            if (offset <= fragment.Top + 0.0001D || offset >= fragment.Bottom - 0.0001D) continue;
            if (!fragment.CanBreakAt(fragment.Start + offset - fragment.Y)) return false;
            double sourceOffset = fragment.Start + offset - fragment.Y;
            ChargeLayoutOperations((long)fragment.Block.BreakOffsets.Count + fragment.Block.SafeBreakRanges.Count,
                "column overflow source cut constraints");
            if (fragment.Block.BreakOffsets.Any(value => Math.Abs(value - sourceOffset) <= 0.0001D)
                || fragment.Block.SafeBreakRanges.Any(range => sourceOffset >= range.Start - 0.0001D
                    && sourceOffset <= range.End + 0.0001D)) continue;
            return false;
        }
        return true;
    }

    /// <summary>Retains paint order while separating positioned descendants from the contents that advance through columns.</summary>
    private IReadOnlyList<ColumnOverflowPaintPiece> SplitColumnOverflowPaint(IReadOnlyList<HtmlRenderVisual> visuals, bool insideBox) {
        var result = new List<ColumnOverflowPaintPiece>();
        foreach (HtmlRenderVisual visual in visuals) result.AddRange(Split(visual));
        return result;

        IReadOnlyList<ColumnOverflowPaintPiece> Split(HtmlRenderVisual visual) {
            CheckCancellation();
            ChargeLayoutOperation("column overflow paint envelope");
            // A float or a page can already have taken a part of the box.
            if (visual.PaintProjectionIdentity is ColumnBoxPaint box && Math.Abs(visual.Height - box.Height) <= 0.0001D)
                return new[] { new ColumnOverflowPaintPiece(visual, false, box.Block, visual.X - box.X, visual.Y - box.Y) };
            // Everything in a positioned box is out of the flow around the box.
            bool positioned = visual.IsOutOfFlowPaint && !insideBox;
            if (positioned || visual.PaintChildren is not { Count: > 0 } children)
                return new[] { new ColumnOverflowPaintPiece(visual, positioned && !visual.FollowsColumnStaticPosition) };
            var pieces = new List<(ColumnOverflowPaintPiece First, List<HtmlRenderVisual> Visuals)>();
            foreach (HtmlRenderVisual child in children) {
                foreach (ColumnOverflowPaintPiece piece in Split(child)) {
                    if (pieces.Count == 0 || pieces[pieces.Count - 1].First.Positioned != piece.Positioned
                        || !ReferenceEquals(pieces[pieces.Count - 1].First.Box, piece.Box)) pieces.Add((piece, new List<HtmlRenderVisual>()));
                    pieces[pieces.Count - 1].Visuals.Add(piece.Visual);
                }
            }
            if (pieces.Count == 1)
                return new[] { pieces[0].First.Around(visual) };
            object identity = visual.PaintProjectionIdentity ?? new object();
            int textOwner = pieces.FindIndex(piece => !piece.First.Positioned && piece.First.Box == null);
            if (textOwner < 0) textOwner = 0;
            var projected = new List<ColumnOverflowPaintPiece>(pieces.Count);
            for (int index = 0; index < pieces.Count; index++) {
                CheckCancellation();
                ChargeLayoutOperation("column overflow split envelope materialization");
                (ColumnOverflowPaintPiece first, List<HtmlRenderVisual> content) = pieces[index];
                projected.Add(first.Around(
                    visual.ProjectPaintChildren(content, 0D, 0D, visual.PaintOrder, ownsLogicalText: index == textOwner)
                        .IdentifyPaintProjection(identity)));
            }
            return projected;
        }
    }

    private long CountColumnOverflowPaintNodes(HtmlRenderVisual visual) {
        long count = 0;
        var pending = new Stack<HtmlRenderVisual>();
        pending.Push(visual);
        while (pending.Count > 0) {
            CheckCancellation();
            ChargeLayoutOperation("column overflow source paint cost");
            HtmlRenderVisual current = pending.Pop();
            count++;
            if (current.PaintChildren is not { } children) continue;
            foreach (HtmlRenderVisual child in children) pending.Push(child);
        }
        return count;
    }

    /// <summary>A column-ending automatic static point belongs to the following column, while its box advances normally.</summary>
    private double ResolveColumnStaticPositionPaintExtent(IReadOnlyList<HtmlRenderVisual> visuals) {
        double extent = 0D;
        var pending = new Stack<HtmlRenderVisual>(visuals);
        while (pending.Count > 0) {
            CheckCancellation();
            ChargeLayoutOperation("column positioned static point extent");
            HtmlRenderVisual visual = pending.Pop();
            if (visual.IsOutOfFlowPaint) {
                if (visual.FollowsColumnStaticPosition)
                    extent = Math.Max(extent, visual.LayoutY + visual.LayoutHeight);
                continue;
            }
            if (visual.PaintChildren is not { } children) continue;
            foreach (HtmlRenderVisual child in children) pending.Push(child);
        }
        return extent;
    }

    /// <summary>A visual, and the positioned box that it belongs to with the place of its top left corner.</summary>
    private sealed record ColumnOverflowPaintPiece(HtmlRenderVisual Visual, bool Positioned, HtmlRenderFlowBlock? Box = null, double X = 0D, double Y = 0D) {
        internal ColumnOverflowPaintPiece Around(HtmlRenderVisual visual) => this with { Visual = visual };
    }
}
