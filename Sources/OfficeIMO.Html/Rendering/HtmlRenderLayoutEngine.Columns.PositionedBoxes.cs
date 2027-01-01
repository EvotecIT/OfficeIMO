using System.Runtime.CompilerServices;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>The place of a visual in the positioned box that it belongs to.</summary>
    private sealed record ColumnBoxPaint(HtmlRenderFlowBlock Block, double X, double Y, double Height);

    /// <summary>Neighboring paint of a block in columns: that of one positioned box, or that of the content beside the boxes.</summary>
    /// <param name="Visuals">The paint, which starts at the top left corner of the box when it belongs to one.</param>
    /// <param name="Positioned">Whether the paint stays in the column where the block starts.</param>
    /// <param name="Box">The positioned box with its own rows, lines and breaks.</param>
    /// <param name="X">Where the box starts from the left edge of the block.</param>
    /// <param name="Y">Where the box starts below the top of the block.</param>
    private sealed record ColumnPaintRun(IReadOnlyList<HtmlRenderVisual> Visuals, bool Positioned, HtmlRenderFlowBlock? Box, double X, double Y) {
        /// <summary>Whether the columns make room for the box.</summary>
        internal bool Follows { get; init; }
    }

    private bool _hasColumnBoxes;
    private readonly ConditionalWeakTable<HtmlRenderFlowBlock, IReadOnlyList<ColumnPaintRun>> _columnPaintRuns = new();

    /// <summary>Separates the positioned boxes in a block from its content, in paint order.</summary>
    private IReadOnlyList<ColumnPaintRun> ResolveColumnPaintRuns(HtmlRenderFlowBlock block, bool insideBox) {
        if (_columnPaintRuns.TryGetValue(block, out IReadOnlyList<ColumnPaintRun>? known)) return known;
        var groups = new List<(ColumnOverflowPaintPiece First, List<HtmlRenderVisual> Visuals)>();
        foreach (ColumnOverflowPaintPiece piece in SplitColumnOverflowPaint(block.Visuals, insideBox)) {
            if (piece.Box != null && groups.Count > 0 && ReferenceEquals(groups[groups.Count - 1].First.Box, piece.Box)) groups[groups.Count - 1].Visuals.Add(piece.Visual);
            else groups.Add((piece, new List<HtmlRenderVisual> { piece.Visual }));
        }
        var runs = new List<ColumnPaintRun>(groups.Count);
        foreach ((ColumnOverflowPaintPiece first, List<HtmlRenderVisual> visuals) in groups) {
            if (first.Box == null) {
                runs.Add(new ColumnPaintRun(visuals, first.Positioned, null, 0D, 0D));
                continue;
            }
            bool follows = false;
            for (int index = 0; index < visuals.Count; index++) {
                follows |= ResolveColumnStaticPositionPaintExtent(new[] { visuals[index] }) > 0D;
                visuals[index] = ForgetColumnBoxes(visuals[index].Translate(-first.X, -first.Y, visuals[index].PaintOrder), first.Box);
            }
            runs.Add(new ColumnPaintRun(visuals, false, first.Box.WithVisuals(visuals), first.X, first.Y) { Follows = follows });
        }
        _columnPaintRuns.Add(block, runs);
        return runs;
    }

    /// <summary>Leaves a box that is in its columns to the pages.</summary>
    /// <param name="visual">A fresh copy of the paint.</param>
    /// <param name="box">The box, or null for all boxes.</param>
    private HtmlRenderVisual ForgetColumnBoxes(HtmlRenderVisual visual, HtmlRenderFlowBlock? box = null) {
        CheckCancellation();
        ChargeLayoutOperation("column positioned box paint");
        if (visual.PaintProjectionIdentity is ColumnBoxPaint paint && (box == null || ReferenceEquals(paint.Block, box))) visual.IdentifyPaintProjection(null);
        (visual as HtmlRenderSemanticGroup)?.KeepVisuals();
        if (visual.PaintChildren is { } children) foreach (HtmlRenderVisual child in children) ForgetColumnBoxes(child, box);
        return visual;
    }

    /// <summary>Whether a positioned box in the content has a page break, so that the columns need their pages.</summary>
    private bool HasPageBreaksInColumnBoxes(IReadOnlyList<HtmlRenderFlowBlock> blocks) => _hasColumnBoxes
        && blocks.Any(block => ResolveColumnPaintRuns(block.ColumnOverflowContent ?? block, insideBox: false)
            .Any(run => run.Box != null && ResolveColumnFlowBreaks(new[] { run.Box }).HasPageBreaks));

    // The height of containing blocks above the content that starts a page, and the content that the layout starts with.
    private readonly Dictionary<(IElement ContainingBlock, IElement Content, int Characters), double> _containingHeightsBeforePages = new();
    private (IElement Content, int Characters)? _resumedContent;

    /// <summary>Records how much of the containing blocks inside a column child lies above the content that starts a page.</summary>
    private void RecordContainingHeights(HtmlRenderFlowBlock child, double cut, HtmlInlineBreakProgress start) {
        if (!_hasColumnBoxes || child.OwnerElement is not { } outer || !_layoutStyles.TryGetValue(outer, out HtmlRenderBoxStyle? outerStyle)) return;
        double top = outerStyle.MarginTop + outerStyle.BorderTopWidth - child.LeadingFlowAdjustment;
        for (IElement? element = start.OwnerElement; element != null; element = element.ParentElement) {
            ChargeLayoutOperation("continued containing blocks");
            if (_localPositionedElements.ContainsKey(element) && _layoutStyles.TryGetValue(element, out HtmlRenderBoxStyle? style)
                && TryResolveContentOrigin(element, outer, out PositionedPoint origin)) {
                _containingHeightsBeforePages[(element, start.OwnerElement!, start.LogicalCharacters)] =
                    Math.Max(0D, cut - top - origin.Y + style.PaddingTop) + ResumedContainingHeight(element);
            }
            if (ReferenceEquals(element, outer)) break;
        }
    }

    private double ResumedContainingHeight(IElement containingBlock) => _resumedContent is { } resumed
        && _containingHeightsBeforePages.TryGetValue((containingBlock, resumed.Content, resumed.Characters), out double height) ? height : 0D;

    // Whether positioned boxes continue below the columns of pages, so that what follows the columns overlaps them.
    private bool _columnBoxesContinue;

    /// <summary>A part of a positioned box in columns.</summary>
    /// <param name="Box">The same object for all parts of a box.</param>
    /// <param name="IsBesideColumns">Whether the part needs a column beside those of the set. It does not widen the page, as in browsers.</param>
    internal sealed class ColumnBoxPart(object Box, bool IsBesideColumns) {
        internal object Box { get; } = Box;
        internal bool IsBesideColumns { get; } = IsBesideColumns;
    }

    private HtmlRenderVisual PlaceColumnVisual(MultiColumnFragment fragment, int requestedCount, HtmlRenderVisual placed) {
        if (_hasColumnBoxes && _columnContentDepth == 0) ForgetColumnBoxes(placed);
        if (fragment.Box == null || _options.Mode != HtmlRenderMode.Paged) return placed;
        _hasColumnBoxParts = true;
        return placed.IdentifyPaintProjection(new ColumnBoxPart(fragment.Box, fragment.Column >= requestedCount));
    }

    private bool _hasColumnBoxParts;

    /// <summary>Whether a positioned box in columns goes on below an offset. Only the content around it could start there with new lines.</summary>
    private bool CutsColumnBox(HtmlRenderFlowBlock block, double offset) {
        if (!_hasColumnBoxParts) return false;
        var above = new HashSet<object>();
        var below = new HashSet<object>();
        foreach (HtmlRenderVisual visual in block.Visuals) Collect(visual);
        return above.Overlaps(below);

        void Collect(HtmlRenderVisual visual) {
            CheckCancellation();
            ChargeLayoutOperation("column boxes at a page end");
            if (visual.PaintProjectionIdentity is ColumnBoxPart part) (visual.LayoutY < offset - 0.0001D ? above : below).Add(part.Box);
            else if (visual.InvariantPaintChildren is { } children) foreach (HtmlRenderVisual child in children) Collect(child);
        }
    }

    /// <summary>Reports the columns of positioned boxes that lie beside the paper.</summary>
    private void ReportColumnsOutsidePages(IReadOnlyList<HtmlRenderPage> pages) {
        if (!_hasColumnBoxParts) return;
        foreach (HtmlRenderPage page in pages) {
            if (!page.Scene.Any(visual => IsOutside(visual, page.Width))) continue;
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported,
                "A positioned box needs more columns than the page has room for, and its last columns lie outside the page.",
                OfficeDiagnosticSeverity.Warning, "document", "page=" + page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture));
            return;
        }

        bool IsOutside(HtmlRenderVisual visual, double width) {
            ChargeLayoutOperation("columns outside the page");
            return visual.PaintProjectionIdentity is ColumnBoxPart part ? part.IsBesideColumns && visual.X + visual.Width > width + 0.0001D
                : visual.InvariantPaintChildren is { } children && children.Any(child => IsOutside(child, width));
        }
    }

    /// <summary>
    /// Divides a positioned box from its place in the columns on, with its own rows, lines and breaks. The fragments are
    /// the parts of the block that the box belongs to.
    /// </summary>
    private MultiColumnPlan PlanColumnBox(ColumnPaintRun run, IReadOnlyList<MultiColumnFragment> fragments, double height, int maximumColumns,
        bool throwOnLimit, ColumnPageBands? pageBands, ColumnNotePlan? notes = null, ColumnEdgeFloatPlan? floats = null) {
        MultiColumnFragment origin = fragments[0];
        foreach (MultiColumnFragment fragment in fragments) if (fragment.Start <= run.Y + 0.0001D) origin = fragment;
        return BuildMultiColumnPlan(new[] { run.Box! }, height, maximumColumns, throwOnLimit, notes, floats, pageBands,
            initialColumn: origin.Column, initialY: origin.Y + run.Y - origin.Start);
    }

    /// <summary>Whether a box is whole in the part of its block where it starts, so that it can stay in its paint.</summary>
    private static bool StaysInFragment(ColumnPaintRun run, MultiColumnPlan plan, IReadOnlyList<MultiColumnFragment> fragments) =>
        plan.Fragments.Count <= 1 && run.Box!.ColumnOverflowContent == null
        && fragments.Any(fragment => plan.Fragments.Count == 0 || fragment.Column == plan.Fragments[0].Column
            && (fragment.Start <= 0.0001D || fragment.Start <= run.Y + 0.0001D)
            && run.Y + run.Box.Height <= fragment.End + 0.0001D);
}
