using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>Boxes that take their place from a table, a row group or a row.</summary>
internal sealed partial class HtmlRenderLayoutEngine {
    // The elements between positioned boxes and their containing blocks. Only their cells need a recorded place.
    private readonly HashSet<IElement> _positionedBoxAncestors = new();

    private void RecordPositionedBoxAncestors(IElement directParent, IElement containingBlock) {
        for (IElement? ancestor = directParent; ancestor != null && !ReferenceEquals(ancestor, containingBlock); ancestor = ancestor.ParentElement)
            _positionedBoxAncestors.Add(ancestor);
    }

    /// <summary>Records where the content of a cell starts, for boxes inside it that keep their place in the flow and for columns that pages divide.</summary>
    private void RecordTableCellPlacement(IElement table, HtmlRenderBoxStyle tableStyle, TableRowLayout row, HtmlRenderRectangle rowBox,
        HtmlRenderRectangle groupBox, TableCellLayout cell, double cellX) {
        if (cell.Anonymous || !_positionedBoxAncestors.Contains(cell.Element) && PagedColumnsInside(cell.Element).Count == 0) return;
        IElement parent = table;
        double left = tableStyle.MarginLeft + tableStyle.BorderLeftWidth + tableStyle.PaddingLeft;
        double top = tableStyle.MarginTop + tableStyle.BorderTopWidth + tableStyle.PaddingTop;
        if (!row.Anonymous) RecordPart(row.Element, row.Style, rowBox, row.GroupElement);
        else if (row.GroupElement != null) RecordPart(row.GroupElement, row.GroupStyle!, groupBox, null);
        HtmlRenderBoxStyle style = cell.Style.Clone();
        style.MarginTop = style.MarginLeft = 0D;
        style.PaddingTop = Math.Max(0D, cell.ContentOffsetY - style.BorderTopWidth);
        StoreNormalFlowPlacement(cell.Element, parent, cellX - left, rowBox.Y - top, style);

        void RecordPart(IElement element, HtmlRenderBoxStyle source, HtmlRenderRectangle box, IElement? group) {
            if (group != null) RecordPart(group, row.GroupStyle!, groupBox, null);
            StoreNormalFlowPlacement(element, parent, box.X - left, box.Y - top, WithoutTableBoxInsets(source));
            parent = element;
            left = box.X;
            top = box.Y;
        }
    }

    private static void RepeatRowBoxes(List<HtmlRenderVisual> boxes, int start, double groupStart, List<HtmlRenderVisual> target) {
        for (int index = start; index < boxes.Count; index++) target.Add(boxes[index].Translate(0D, -groupStart, target.Count));
    }

    /// <summary>Whether boxes with a negative z-index stay above the background of their table.</summary>
    private static bool EstablishesTableStackingContext(HtmlRenderBoxStyle style) =>
        style.IsStackingLayer || style.Position is "fixed" or "sticky" || PaintsAsTableGroup(style) || style.ClipPath != "none"
        || style.Position == "relative" && !style.ZIndex.Equals("auto", StringComparison.OrdinalIgnoreCase);

    private bool IsInRepeatedTableGroup(IElement element) {
        for (IElement? ancestor = element; ancestor != null; ancestor = ancestor.ParentElement) {
            if (_layoutStyles.TryGetValue(ancestor, out HtmlRenderBoxStyle? style)
                ? style.Display is "table-header-group" or "table-footer-group" : ancestor.LocalName is "thead" or "tfoot") return true;
        }
        return false;
    }

    /// <summary>Rows and row groups have no margins, borders or padding of their own.</summary>
    private static HtmlRenderBoxStyle WithoutTableBoxInsets(HtmlRenderBoxStyle source) {
        HtmlRenderBoxStyle style = source.Clone();
        style.MarginTop = style.MarginRight = style.MarginBottom = style.MarginLeft = 0D;
        style.PaddingTop = style.PaddingRight = style.PaddingBottom = style.PaddingLeft = 0D;
        style.Borders = HtmlRenderBorderEdges.Uniform(0D, "none", style.Color);
        return style;
    }

    /// <summary>The boxes positioned against a row or a row group, with the opacity and other effects of the parts around them.</summary>
    private void AppendTablePartPositionedVisuals(IElement element, HtmlRenderRectangle box, HtmlRenderBoxStyle style,
        HtmlRenderBoxStyle? groupStyle, HtmlRenderRectangle groupBox, PositionedPaintBand band,
        List<HtmlRenderVisual> target, List<HtmlCssRunningStringAssignment> runningStringAssignments) {
        if (!_localPositionedElements.ContainsKey(element)) return;
        _layoutStyles[element] = WithoutTableBoxInsets(style);
        var positioned = new List<HtmlRenderVisual>();
        AppendLocalPositionedVisuals(element, box.Width, Math.Max(0.01D, box.Height), box.X, box.Y, band, positioned, runningStringAssignments);
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        positioned = ApplyTableGroupEffects(positioned, style, box, box.X, box.Y, box.Width, box.Height, source);
        if (groupStyle != null)
            positioned = ApplyTableGroupEffects(positioned, groupStyle, groupBox, box.X, box.Y, box.Width, box.Height, source);
        foreach (HtmlRenderVisual visual in positioned) target.Add(visual.Translate(0D, 0D, target.Count));
    }

    /// <summary>The boxes positioned against a table. Their area includes its captions, but not its borders.</summary>
    private void AppendTablePositionedVisuals(IElement table, HtmlRenderBoxStyle style, double tableWidth, double heightWithCaptions,
        PositionedPaintBand band, List<HtmlRenderVisual> target, List<HtmlCssRunningStringAssignment> runningStringAssignments) =>
        AppendLocalPositionedVisuals(table,
            Math.Max(1D, tableWidth - style.BorderLeftWidth - style.BorderRightWidth),
            Math.Max(0.01D, heightWithCaptions - style.BorderTopWidth - style.BorderBottomWidth),
            style.MarginLeft + style.BorderLeftWidth, style.MarginTop + style.BorderTopWidth, band, target, runningStringAssignments);
}
