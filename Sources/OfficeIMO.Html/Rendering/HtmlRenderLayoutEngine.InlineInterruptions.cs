using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // A block inside a non-atomic inline interrupts the surrounding line flow. Keep
    // the block's pagination contract instead of disguising it as an inline image.
    private HtmlInlineLayout LayoutInterruptedInlineRuns(
        IReadOnlyList<HtmlInlineRun> runs,
        double width,
        HtmlRenderBoxStyle paragraphStyle,
        IElement? formattingContainer) {
        var blocks = new List<HtmlRenderFlowBlock>();
        var pending = new List<HtmlInlineRun>();
        var captures = new List<InlinePaintCapture?>();
        var blockRuns = new List<HtmlInlineRun?>();
        bool hasInlineLineBoxes = false;
        bool vertical = IsVerticalWritingMode(paragraphStyle.WritingMode);
        void Flush() {
            CheckCancellation();
            if (pending.Count == 0) return;
            var capture = new InlinePaintCapture(this);
            // The enclosing inline scopes were prepared before the block split.
            // A later chunk can contain a closing boundary without its opening.
            HtmlInlineLayout inline = LayoutInlineRuns(pending, width, blocks.Count == 0 ? paragraphStyle : WithoutTextIndent(paragraphStyle),
                formattingContainer, paintCapture: capture, inlineEdgesPrepared: true);
            pending.Clear();
            if (inline.Visuals.Count == 0 && inline.HasInFlowLineBoxes != true) return;
            hasInlineLineBoxes |= inline.HasInFlowLineBoxes == true;
            if (vertical && formattingContainer != null) {
                capture = TurnInlineCapture(capture, inline, paragraphStyle, formattingContainer, width);
                inline = TransformSidewaysVerticalInlineLayout(inline, paragraphStyle, formattingContainer, width);
            }
            captures.Add(capture);
            blockRuns.Add(null);
            var inlineBlock = new HtmlRenderFlowBlock(width, inline.Height, inline.Visuals,
                HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, false,
                formattingContainer == null ? "anonymous-block" : HtmlRenderStyleResolver.DescribeSource(formattingContainer),
                inline.BreakOffsets, inline.LineBreakOffsets, paragraphStyle.Orphans, paragraphStyle.Widows,
                lineBreakGroups: inline.LineBreakGroups, continuationGroups: inline.ContinuationGroups,
                trailingGroups: inline.TrailingGroups, forcedBreaks: inline.ForcedBreaks,
                pageName: paragraphStyle.PageName, runningStringAssignments: inline.RunningStringAssignments,
                layoutViewportWidth: CssViewportWidth, layoutViewportHeight: CssViewportHeight,
                pagedPaintExtent: inline.PagedPaintExtent, avoidBreakRanges: inline.AvoidBreakRanges,
                safeBreakRanges: inline.SafeBreakRanges);
            inlineBlock.HasZeroHeightOrdinaryContent = inline.Height == 0D && inline.HasInFlowLineBoxes == true;
            blocks.Add(inlineBlock);
        }
        foreach (HtmlInlineRun run in runs) {
            CheckCancellation();
            ChargeLayoutOperation("interrupted inline run scan");
            if (!run.IsBlockInterruption) {
                pending.Add(run);
                continue;
            }
            Flush();
            HtmlRenderFlowBlock block = run.AtomicBlock!;
            if (run.LinkUri != null && !AtomicRunOwnsAnchorFragment(run, block)) {
                var visuals = block.Visuals.ToList();
                OfficeShape link = OfficeShape.Rectangle(Math.Max(0.01D, block.Width), Math.Max(0.01D, block.Height));
                link.FillColor = null;
                link.StrokeWidth = 0D;
                visuals.Add(new HtmlRenderShape(link, 0D, 0D, visuals.Count, run.LinkUri, run.Source));
                block = block.WithVisuals(visuals);
            }
            block = block.TranslateRelativePaint(run.PaintOffsetX, run.PaintOffsetY);
            blocks.Add(block);
            captures.Add(null);
            blockRuns.Add(run);
        }
        Flush();
        if (!vertical) CollapseInterruptedBlockMargins(blocks);
        bool ordinaryChunks = !vertical && captures.Any(capture => capture != null)
            && captures.Where(capture => capture != null).All(capture => capture!.IsOrdinaryText);
        var paintChunks = ordinaryChunks ? new List<InlinePaintCapture>() : null;
        var combined = new InlinePaintCapture(this);
        var breaks = new List<double>();
        var safeBreakRanges = new List<HtmlRenderBreakRange>();
        var assignments = new List<HtmlCssRunningStringAssignment>();
        var forced = new List<HtmlRenderForcedBreak>();
        var lines = new List<HtmlRenderLineBreakGroup>();
        var continuations = new List<HtmlRenderContinuationGroup>();
        var trailing = new List<HtmlRenderTrailingGroup>();
        var keeps = new List<HtmlRenderAvoidBreakRange>();
        double height = 0D;
        double paintExtent = 0D;
        double blocksWidth = 0D;
        double[] positions = vertical ? PlaceVerticalBlocks(blocks, paragraphStyle, out blocksWidth) : Array.Empty<double>();
        double verticalOrigin = StartsVerticalBlocksAtRight(paragraphStyle.WritingMode) ? blocksWidth : 0D;
        string? pageName = blocks.FirstOrDefault()?.PageName;
        object[] flowBoundaries = CreateFlowBoundaries(blocks);
        for (int index = 0; index < blocks.Count; index++) {
            CheckCancellation();
            ChargeLayoutOperation("interrupted inline block capture");
            HtmlRenderFlowBlock block = blocks[index];
            InlinePaintCapture? capture = captures[index];
            if (capture == null) {
                capture = new InlinePaintCapture(this);
                HtmlInlineRun run = blockRuns[index]!;
                RecordInlineOwnerGeometry(run, formattingContainer, 0D, 0D, block.Width, block.Height,
                    capture.Bounds, decorationFragment: false);
                foreach (HtmlRenderVisual visual in block.Visuals) {
                    CheckCancellation();
                    ChargeLayoutOperation("interrupted inline block visuals");
                    AddInlineOwnedVisual(capture.Visuals, capture.Owned, ApplyInlineElementSemantics(visual, run),
                        run.OwnerElement, formattingContainer);
                }
            }
            double offsetX = 0D;
            double offsetY = vertical ? 0D : height;
            if (!vertical) {
                AppendKeepWithNextRange(blocks, index, offsetY, keeps);
                if (block.AvoidBreakInsideScope != HtmlFragmentationScope.None)
                    keeps.Add(new HtmlRenderAvoidBreakRange(offsetY, offsetY + block.Height, Scope: block.AvoidBreakInsideScope));
                foreach (HtmlRenderAvoidBreakRange range in block.AvoidBreakRanges) {
                    ChargeLayoutOperation("interrupted inline keep ranges");
                    keeps.Add(range.Translate(offsetY));
                }
                safeBreakRanges.AddRange(block.SafeBreakRanges.Select(range => range.Translate(offsetY)));
            }
            if (vertical) {
                offsetX = verticalOrigin + positions[index];
                offsetY = VerticalBlockTop(block, paragraphStyle, width);
            }
            combined.Merge(capture, offsetX, offsetY);
            if (paintChunks != null) {
                var chunk = new InlinePaintCapture(this);
                chunk.Merge(capture, offsetX, offsetY);
                paintChunks.Add(chunk);
            }
            paintExtent = Math.Max(paintExtent, offsetY + block.PagedPaintExtent);
            if (index > 0 && !string.Equals(pageName, block.PageName, StringComparison.Ordinal)) {
                forced.Add(new HtmlRenderForcedBreak(offsetY, HtmlPageBreakTarget.Page, block.PageName,
                    changesPageName: true, boundary: flowBoundaries[index]));
            }
            pageName = block.PageName;
            if (!vertical) AppendChildForcedBreaks(blocks, index, offsetY, forced, flowBoundaries);
            else {
                if (block.BreakBefore != HtmlPageBreakTarget.None) forced.Add(new HtmlRenderForcedBreak(offsetY, block.BreakBefore));
                foreach (HtmlRenderForcedBreak item in block.ForcedBreaks) forced.Add(item.Translate(offsetY));
            }
            foreach (double offset in block.BreakOffsets) breaks.Add(offsetY + offset);
            foreach (HtmlRenderLineBreakGroup group in block.LineBreakGroups) lines.Add(group.Translate(offsetY));
            foreach (HtmlRenderContinuationGroup group in block.ContinuationGroups) continuations.Add(group.Translate(offsetX, offsetY));
            foreach (HtmlRenderTrailingGroup group in block.TrailingGroups) trailing.Add(group.Translate(offsetX, offsetY));
            foreach (HtmlCssRunningStringAssignment assignment in block.RunningStringAssignments) assignments.Add(assignment.Translate(offsetY));
            height = vertical ? Math.Max(height, block.Height) : height + block.NormalFlowAdvance;
            if (vertical && block.BreakAfter != HtmlPageBreakTarget.None)
                forced.Add(new HtmlRenderForcedBreak(height, block.BreakAfter));
        }
        IReadOnlyList<HtmlRenderVisual> painted = ComposeInlinePositionedVisuals(
            combined.Visuals, combined.Owned, combined.Bounds, formattingContainer, isInlineContinuation: false, paintChunks: paintChunks);
        var aggregate = new HtmlRenderFlowBlock(width, Math.Max(0D, height), painted,
            HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, false,
            formattingContainer == null ? "anonymous-block" : HtmlRenderStyleResolver.DescribeSource(formattingContainer),
            breaks, lineBreakGroups: lines, continuationGroups: continuations, trailingGroups: trailing,
            hasCollapsibleMargins: blocks.Count > 0 && (blocks[0].HasCollapsibleMargins || blocks[blocks.Count - 1].HasCollapsibleMargins),
            collapsibleMarginTop: blocks.Count > 0 && blocks[0].HasCollapsibleMargins ? blocks[0].CollapsibleMarginTop : 0D,
            collapsibleMarginBottom: blocks.Count > 0 && blocks[blocks.Count - 1].HasCollapsibleMargins ? blocks[blocks.Count - 1].CollapsibleMarginBottom : 0D,
            // Vertical blocks are placed by the width of their owner, which is not the width of all of them.
            ownerElement: vertical ? null : blocks.FirstOrDefault()?.OwnerElement ?? blocks.LastOrDefault()?.OwnerElement,
            collapsesThrough: blocks.Count > 0 && blocks.All(block => block.CollapsesThrough),
            pageName: blocks.FirstOrDefault()?.PageName, runningStringAssignments: assignments, forcedBreaks: forced,
            layoutViewportWidth: CssViewportWidth, layoutViewportHeight: CssViewportHeight,
            pagedPaintExtent: paintExtent, unclampedHeight: height, avoidBreakRanges: keeps,
            safeBreakRanges: ConstrainParallelPaintBreakRanges(
                HtmlRenderBreakRange.Normalize(safeBreakRanges, paintExtent), painted));
        aggregate.HasZeroHeightOrdinaryContent = height == 0D && hasInlineLineBoxes
            && blocks.All(block => block.Height == 0D);
        return new HtmlInlineLayout(painted, height, breaks, assignments, interruptedFlow: aggregate,
            lineBreakGroups: aggregate.LineBreakGroups, avoidBreakRanges: aggregate.AvoidBreakRanges,
            pagedPaintExtent: paintExtent, hasInFlowLineBoxes: hasInlineLineBoxes ? true : (bool?)null,
            safeBreakRanges: aggregate.SafeBreakRanges);
    }

    private void CollapseInterruptedBlockMargins(List<HtmlRenderFlowBlock> blocks) {
        var adjoining = new AdjoiningMarginState();
        for (int index = 0; index < blocks.Count; index++) {
            CheckCancellation();
            ChargeLayoutOperation("interrupted inline margin scan");
            HtmlRenderFlowBlock block = blocks[index];
            if (StartsPageMarginGroup(index > 0 ? blocks[index - 1] : null, block)) adjoining.Clear();
            if (!block.HasCollapsibleMargins) {
                adjoining.Clear();
                continue;
            }
            if (adjoining.Count > 0) {
                adjoining.Add(block.CollapsibleMarginTopGroup);
                if (!block.CollapsesThrough) block = block.AdjustLeadingFlowSpace(adjoining.Allocated - adjoining.Collapsed);
            }
            if (block.CollapsesThrough) {
                if (adjoining.Count == 0) adjoining.Reset(block.CollapsibleMarginTopGroup);
                adjoining.Add(block.CollapsibleMarginBottomGroup);
                block = block.AdjustTrailingFlowSpace(adjoining.Allocated - adjoining.Collapsed);
                adjoining.SetAllocated(adjoining.Collapsed);
            } else {
                adjoining.Reset(block.CollapsibleMarginBottomGroup);
            }
            blocks[index] = block;
        }
    }

}
