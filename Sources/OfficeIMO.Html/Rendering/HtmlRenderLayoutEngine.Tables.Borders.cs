using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddCollapsedTableBorders(
        ICollection<HtmlRenderVisual> visuals,
        IElement table,
        HtmlRenderBoxStyle tableStyle,
        CollapsedTableBorderLayout? borderLayout,
        IReadOnlyList<TableRowLayout> rows,
        IReadOnlyList<double> columnWidths,
        IReadOnlyList<double> columnOffsets,
        double x,
        double y,
        HtmlRenderBorderLines.Grid? lines = null) {
        if (borderLayout == null) return;
        bool rtl = tableStyle.Direction == "rtl";
        double gridWidth = columnWidths.Sum();
        double[] rowOffsets = new double[rows.Count + 1];
        for (int row = 1; row < rowOffsets.Length; row++) rowOffsets[row] = rowOffsets[row - 1] + rows[row - 1].Height;
        string source = DescribeCollapsedBorders(table);
        var shapes = new HtmlRenderShape.CollapsedBorderStrokeShapes();
        CollapsedBorderGrid winners = borderLayout.Winners;
        // Visit the grid in its paint order, horizontal rules first, then by boundary and segment.
        // Only these in-range keys paint, so no sorted copy of the winners is needed. A resolved
        // grid has a winner for nearly every slot, so the scan costs about the same as the winners;
        // cancellation is still checked for every slot, including empty ones.
        for (int boundary = 0; boundary < rowOffsets.Length; boundary++) {
            for (int segment = 0; segment < columnWidths.Count; segment++) {
                CheckCancellation();
                if (!winners.TryGetBorder(new CollapsedBorderKey(true, boundary, segment), out HtmlRenderBorderSide border)) continue;
                if (!border.IsPainted) continue;
                // The grid ends at the centres of the outer strokes. Complete the
                // two outside corners where matching solid borders meet.
                double leading = segment == 0 ? CornerExtension(boundary, 0, border) : 0D;
                double trailing = segment == columnWidths.Count - 1
                    ? CornerExtension(boundary, columnWidths.Count, border) : 0D;
                double left = rtl ? gridWidth - columnOffsets[segment] - columnWidths[segment] - trailing
                    : columnOffsets[segment] - leading;
                AddCollapsedBorderLine(
                    visuals,
                    horizontal: true,
                    x + left,
                    y + rowOffsets[boundary],
                    columnWidths[segment] + leading + trailing,
                    border,
                    new HtmlRenderBorderLineSource(source, "-h-", boundary, segment),
                    shapes, lines);
            }
        }
        for (int boundary = 0; boundary <= columnOffsets.Count; boundary++) {
            for (int segment = 0; segment < rows.Count; segment++) {
                CheckCancellation();
                if (!winners.TryGetBorder(new CollapsedBorderKey(false, boundary, segment), out HtmlRenderBorderSide border)) continue;
                if (!border.IsPainted) continue;
                // Where the horizontal strokes touch across an empty row,
                // join matching vertical edges at the centre of that rule.
                double start = rowOffsets[segment] - EmptyRowJoin(segment - 1, boundary, border);
                double end = rowOffsets[segment + 1] + EmptyRowJoin(segment + 1, boundary, border);
                double logicalBoundaryX = boundary == columnWidths.Count ? gridWidth : columnOffsets[boundary];
                double boundaryX = x + (rtl ? gridWidth - logicalBoundaryX : logicalBoundaryX);
                AddCollapsedBorderLine(
                    visuals,
                    horizontal: false,
                    boundaryX,
                    y + start,
                    end - start,
                    border,
                    new HtmlRenderBorderLineSource(source, "-v-", boundary, segment),
                    shapes, lines);
            }
        }

        double CornerExtension(int row, int column, HtmlRenderBorderSide edge) {
            if (row != 0 && row != rows.Count || edge.Style != "solid" || edge.Color.A != byte.MaxValue) return 0D;
            var key = new CollapsedBorderKey(false, column, row == 0 ? 0 : row - 1);
            return winners.TryGetBorder(key, out var side) && edge.Equals(side) ? edge.Width / 2D : 0D;
        }

        double EmptyRowJoin(int row, int boundary, HtmlRenderBorderSide edge) {
            if (row <= 0 || row >= rows.Count - 1 || rows[row].Cells.Count != 0
                || edge.Style != "solid" || rows[row].Height <= 0D) return 0D;
            // Repeated row groups copy complete strokes. A join must not
            // extend a header or footer stroke outside its reusable bounds.
            if (rows[row - 1].IsHeader != rows[row].IsHeader || rows[row + 1].IsHeader != rows[row].IsHeader
                || rows[row - 1].IsFooter != rows[row].IsFooter || rows[row + 1].IsFooter != rows[row].IsFooter) return 0D;
            if (winners.TryGetBorder(new CollapsedBorderKey(false, boundary, row), out var middle)
                && (middle.Style == "hidden" || middle.ParticipatesInLayout)) return 0D;
            if (!winners.TryGetBorder(new CollapsedBorderKey(false, boundary, row - 1), out var above)
                || !winners.TryGetBorder(new CollapsedBorderKey(false, boundary, row + 1), out var below)
                || !edge.Equals(above) || !edge.Equals(below)) return 0D;
            for (int column = Math.Max(0, boundary - 1); column <= Math.Min(boundary, columnWidths.Count - 1); column++) {
                if (!winners.TryGetBorder(new CollapsedBorderKey(true, row, column), out var top)
                    || !winners.TryGetBorder(new CollapsedBorderKey(true, row + 1, column), out var bottom)
                    || top.Style != "solid" || bottom.Style != "solid"
                    || !top.IsPainted || !bottom.IsPainted
                    || top.Width + bottom.Width < 2D * rows[row].Height) return 0D;
            }
            return rows[row].Height / 2D;
        }
    }

    /// <summary>Retains a resumed body's original grid edge alongside a separately repeated row group.</summary>
    private void AddCollapsedTableHorizontalBoundary(
        ICollection<HtmlRenderVisual> visuals,
        CollapsedTableBorderLayout sourceBorders,
        int boundary,
        IReadOnlyList<double> columnWidths,
        IReadOnlyList<double> columnOffsets,
        double x,
        double y,
        bool rtl,
        string source) {
        double gridWidth = columnWidths.Sum();
        for (int segment = 0; segment < columnWidths.Count; segment++) {
            CheckCancellation();
            if (!sourceBorders.Winners.TryGetBorder(new CollapsedBorderKey(true, boundary, segment),
                out HtmlRenderBorderSide winner) || !winner.IsPainted) continue;
            AddCollapsedBorderLine(visuals, horizontal: true,
                x + (rtl ? gridWidth - columnOffsets[segment] - columnWidths[segment] : columnOffsets[segment]),
                y, columnWidths[segment], winner,
                new HtmlRenderBorderLineSource(source, ":collapsed-border-h-continuation-", boundary, segment));
        }
    }

    private static void AppendRepeatedCollapsedBorders(
        ICollection<HtmlRenderVisual> repeated,
        IEnumerable<HtmlRenderVisual> borders,
        double start,
        double end) {
        // Both strokes of a line belong together, so one of them in the range includes the other.
        var includedHorizontalBorders = new HashSet<string>(StringComparer.Ordinal);
        foreach (HtmlRenderShape border in borders.OfType<HtmlRenderShape>()) {
            if (border.Y >= start - 0.0001D && border.Y <= end + 0.0001D
                && border.Source?.Contains(":collapsed-border-h-", StringComparison.Ordinal) == true)
                includedHorizontalBorders.Add(CollapsedBorderStrokeSource(border.Source!));
        }
        foreach (HtmlRenderShape border in borders.OfType<HtmlRenderShape>()) {
            bool horizontal = border.Source?.Contains(":collapsed-border-h-", StringComparison.Ordinal) == true;
            bool vertical = border.Source?.Contains(":collapsed-border-v-", StringComparison.Ordinal) == true;
            if (horizontal) {
                if (!includedHorizontalBorders.Contains(CollapsedBorderStrokeSource(border.Source!))) continue;
            } else if (!vertical || border.Y < start - 0.0001D
                || border.Y + border.LayoutHeight > end + 0.0001D) continue;
            repeated.Add(border.Translate(0D, -start, repeated.Count));
        }
    }

    private static string DescribeCollapsedBorders(IElement table) => HtmlRenderStyleResolver.DescribeSource(table) + ":collapsed-border";

    /// <summary>
    /// Whether the table and everything around it are plain blocks in the normal flow. Other boxes measure, clip or
    /// repaint the single lines of a grid.
    /// </summary>
    private bool IsInPlainFlow(IElement table) {
        for (IElement? element = table; element != null; element = element.ParentElement) {
            if (!_layoutStyles.TryGetValue(element, out HtmlRenderBoxStyle? style)) {
                // Layout starts at body and records no style for the root element.
                if (!ReferenceEquals(element, _document.DocumentElement)) return false;
                style = _styleResolver.Resolve(element, ActiveSurfaceWidth);
            }
            if (style.Display is not ("block" or "table") || style.Position != "static" || style.FloatSide != "none"
                || style.OverflowX != "visible" || style.OverflowY != "visible" || style.UsedTransform != "none"
                || style.Opacity < 1D || style.HasGroupEffects || style.ClipPath != "none"
                || style.ColumnCount.HasValue || style.ColumnWidth.HasValue || IsVerticalWritingMode(style.WritingMode)) return false;
        }
        return true;
    }

    private static string CollapsedBorderStrokeSource(string source) =>
        source.EndsWith("-outer", StringComparison.Ordinal) ? source.Substring(0, source.Length - 6)
        : source.EndsWith("-inner", StringComparison.Ordinal) ? source.Substring(0, source.Length - 6)
        : source;

    private void AddCollapsedColumnBorders(
        CollapsedBorderGrid winners,
        IElement table,
        HtmlRenderBoxStyle tableStyle,
        int rowCount,
        int columnCount,
        double contentWidth,
        ref int sourceOrder) {
        var groupStyles = new Dictionary<IElement, HtmlRenderBoxStyle>();
        var groupRanges = new Dictionary<IElement, CollapsedColumnGroupRange>();
        int column = 0;
        foreach (IElement element in table.QuerySelectorAll("col").Where(candidate => BelongsToTableColumn(candidate, table))) {
            int span = Math.Min(ReadSpan(element.GetAttribute("span"), columnCount), columnCount - column);
            if (span <= 0) break;
            IElement? group = FindColumnGroup(element, table);
            HtmlRenderBoxStyle parentStyle = tableStyle;
            if (group != null) {
                if (!groupStyles.TryGetValue(group, out HtmlRenderBoxStyle? groupStyle)) {
                    groupStyle = _styleResolver.Resolve(group, contentWidth, tableStyle);
                    groupStyles[group] = groupStyle;
                    _layoutStyles[group] = groupStyle.Clone();
                }
                parentStyle = groupStyle;
                if (groupRanges.TryGetValue(group, out CollapsedColumnGroupRange range)) {
                    groupRanges[group] = new CollapsedColumnGroupRange(range.Start, column + span, groupStyle);
                } else {
                    groupRanges[group] = new CollapsedColumnGroupRange(column, column + span, groupStyle);
                }
            }

            HtmlRenderBoxStyle columnStyle = _styleResolver.Resolve(element, contentWidth, parentStyle);
            _layoutStyles[element] = columnStyle.Clone();
            AddCollapsedColumnRange(winners, column, column + span, rowCount, columnStyle.Borders, CollapsedBorderOrigin.Column, tableStyle.Direction == "rtl", ref sourceOrder);
            column += span;
            if (column >= columnCount) break;
        }

        foreach (CollapsedColumnGroupRange range in groupRanges.Values.OrderBy(range => range.Start)) {
            AddCollapsedColumnRange(winners, range.Start, range.End, rowCount, range.Style.Borders, CollapsedBorderOrigin.ColumnGroup, tableStyle.Direction == "rtl", ref sourceOrder);
        }
    }

    private static IElement? FindColumnGroup(IElement column, IElement table) {
        IElement? current = column.ParentElement;
        while (current != null && !ReferenceEquals(current, table)) {
            if (string.Equals(current.TagName, "colgroup", StringComparison.OrdinalIgnoreCase)) return current;
            current = current.ParentElement;
        }
        return null;
    }

    private void AddCollapsedColumnRange(
        CollapsedBorderGrid winners,
        int start,
        int end,
        int rowCount,
        HtmlRenderBorderEdges borders,
        CollapsedBorderOrigin origin,
        bool rtl,
        ref int sourceOrder) {
        AddHorizontalBorderRange(winners, 0, start, end, borders.Top, origin, ref sourceOrder);
        AddHorizontalBorderRange(winners, rowCount, start, end, borders.Bottom, origin, ref sourceOrder);
        AddVerticalBorderRange(winners, rtl ? end : start, 0, rowCount, borders.Left, origin, ref sourceOrder);
        AddVerticalBorderRange(winners, rtl ? start : end, 0, rowCount, borders.Right, origin, ref sourceOrder);
    }

    private void AddCollapsedRowGroupBorders(
        CollapsedBorderGrid winners,
        IReadOnlyList<TableFormattingRow> rows,
        int columnCount,
        bool rtl,
        ref int sourceOrder) {
        int start = 0;
        while (start < rows.Count) {
            IElement? group = rows[start].GroupElement;
            if (group == null || rows[start].GroupStyle == null) {
                start++;
                continue;
            }
            int end = start + 1;
            while (end < rows.Count && ReferenceEquals(rows[end].GroupElement, group)) end++;
            HtmlRenderBorderEdges borders = rows[start].GroupStyle!.Borders;
            AddHorizontalBorderRange(winners, start, 0, columnCount, borders.Top, CollapsedBorderOrigin.RowGroup, ref sourceOrder);
            AddHorizontalBorderRange(winners, end, 0, columnCount, borders.Bottom, CollapsedBorderOrigin.RowGroup, ref sourceOrder);
            AddVerticalBorderRange(winners, rtl ? columnCount : 0, start, end, borders.Left, CollapsedBorderOrigin.RowGroup, ref sourceOrder);
            AddVerticalBorderRange(winners, rtl ? 0 : columnCount, start, end, borders.Right, CollapsedBorderOrigin.RowGroup, ref sourceOrder);
            start = end;
        }
    }

    private void AddHorizontalBorderRange(
        CollapsedBorderGrid winners,
        int boundary,
        int start,
        int end,
        HtmlRenderBorderSide border,
        CollapsedBorderOrigin origin,
        ref int sourceOrder) {
        for (int segment = start; segment < end; segment++) {
            AddCollapsedBorderCandidate(winners, new CollapsedBorderKey(true, boundary, segment), border, origin, sourceOrder++);
        }
    }

    private void AddVerticalBorderRange(
        CollapsedBorderGrid winners,
        int boundary,
        int start,
        int end,
        HtmlRenderBorderSide border,
        CollapsedBorderOrigin origin,
        ref int sourceOrder) {
        for (int segment = start; segment < end; segment++) {
            AddCollapsedBorderCandidate(winners, new CollapsedBorderKey(false, boundary, segment), border, origin, sourceOrder++);
        }
    }

    private void AddCollapsedBorderCandidate(
        CollapsedBorderGrid winners,
        CollapsedBorderKey key,
        HtmlRenderBorderSide border,
        CollapsedBorderOrigin origin,
        int sourceOrder,
        int inlineStart = 0,
        int blockStart = 0) {
        CheckCancellation();
        ChargeLayoutOperation("collapsed-table-border");
        if (border.Style == "none") return;
        var candidate = new CollapsedBorderCandidate(border, origin, sourceOrder, inlineStart, blockStart);
        if (winners.TryGetCandidate(key, out CollapsedBorderCandidate current)) {
            if (CompareCollapsedBorders(candidate, current) >= 0) winners.Set(key, candidate);
            return;
        }
        if (winners.Count >= _options.MaxCollapsedTableBorderSegments) {
            throw HtmlDomLimit.Exceeded(
                HtmlRenderDiagnosticCodes.CollapsedTableBorderLimitExceeded,
                "Collapsed table border resolution exceeded the configured segment limit.",
                nameof(HtmlRenderOptions.MaxCollapsedTableBorderSegments),
                winners.Count + 1L,
                _options.MaxCollapsedTableBorderSegments);
        }
        winners.Set(key, candidate);
    }

    private static int CompareCollapsedBorders(CollapsedBorderCandidate left, CollapsedBorderCandidate right) {
        if (left.Border.Style == "hidden" || right.Border.Style == "hidden") {
            if (left.Border.Style != right.Border.Style) return left.Border.Style == "hidden" ? 1 : -1;
        }
        if (left.Border.Style == "none" || right.Border.Style == "none") {
            if (left.Border.Style != right.Border.Style) return left.Border.Style == "none" ? -1 : 1;
        }
        int width = left.Border.Width.CompareTo(right.Border.Width);
        if (width != 0) return width;
        int style = CollapsedBorderStyleRank(left.Border.Style).CompareTo(CollapsedBorderStyleRank(right.Border.Style));
        if (style != 0) return style;
        int origin = left.Origin.CompareTo(right.Origin);
        if (origin != 0) return origin;
        // Equal-priority colors prefer the cell nearest inline-start (then top).
        // Source column order remains logical for both LTR and RTL tables.
        int inlineStart = right.InlineStart.CompareTo(left.InlineStart);
        if (inlineStart != 0) return inlineStart;
        int blockStart = right.BlockStart.CompareTo(left.BlockStart);
        return blockStart != 0 ? blockStart : right.SourceOrder.CompareTo(left.SourceOrder);
    }

    private static int CollapsedBorderStyleRank(string style) => style switch {
        "double" => 8,
        "solid" => 7,
        "dashed" => 6,
        "dotted" => 5,
        "ridge" => 4,
        "outset" => 3,
        "groove" => 2,
        "inset" => 1,
        _ => 0
    };

    private static void AddCollapsedBorderLine(
        ICollection<HtmlRenderVisual> visuals,
        bool horizontal,
        double x,
        double y,
        double length,
        HtmlRenderBorderSide border,
        in HtmlRenderBorderLineSource source,
        HtmlRenderShape.CollapsedBorderStrokeShapes? shapes = null,
        HtmlRenderBorderLines.Grid? lines = null) {
        if (length <= 0.0001D || border.Width <= 0D) return;
        if (IsThreeDimensionalStroke(border.Style)) {
            HtmlBorderEdge edge = horizontal ? HtmlBorderEdge.Top : HtmlBorderEdge.Left;
            if (border.Style == "inset" || border.Style == "outset") {
                AddCollapsedBorderStroke(
                    visuals, horizontal, x, y, length,
                    ResolveThreeDimensionalColor(border.Color, border.Style, edge, inner: false),
                    border.Width, "solid", source, shapes: shapes, lines: lines);
                return;
            }

            double threeDimensionalStrokeWidth = Math.Max(0.01D, border.Width / 2D);
            double offset = border.Width / 4D;
            AddCollapsedBorderStroke(
                visuals, horizontal, horizontal ? x : x - offset, horizontal ? y - offset : y, length,
                ResolveThreeDimensionalColor(border.Color, border.Style, edge, inner: false),
                threeDimensionalStrokeWidth, "solid", source.With(HtmlRenderBorderStroke.Outer), y, shapes, lines);
            AddCollapsedBorderStroke(
                visuals, horizontal, horizontal ? x : x + offset, horizontal ? y + offset : y, length,
                ResolveThreeDimensionalColor(border.Color, border.Style, edge, inner: true),
                threeDimensionalStrokeWidth, "solid", source.With(HtmlRenderBorderStroke.Inner), y, shapes, lines);
            return;
        }
        if (border.Style != "double") {
            AddCollapsedBorderStroke(visuals, horizontal, x, y, length, border.Color, border.Width, border.Style, source, shapes: shapes, lines: lines);
            return;
        }
        double strokeWidth = Math.Max(0.01D, border.Width / 3D);
        double doubleOffset = border.Width / 3D;
        AddCollapsedBorderStroke(visuals, horizontal, horizontal ? x : x - doubleOffset, horizontal ? y - doubleOffset : y,
            length, border.Color, strokeWidth, "solid", source.With(HtmlRenderBorderStroke.Outer), y, shapes, lines);
        AddCollapsedBorderStroke(visuals, horizontal, horizontal ? x : x + doubleOffset, horizontal ? y + doubleOffset : y,
            length, border.Color, strokeWidth, "solid", source.With(HtmlRenderBorderStroke.Inner), y, shapes, lines);
    }

    private static void AddCollapsedBorderStroke(
        ICollection<HtmlRenderVisual> visuals,
        bool horizontal,
        double x,
        double y,
        double length,
        OfficeColor color,
        double width,
        string style,
        in HtmlRenderBorderLineSource source,
        double? horizontalBoundaryY = null,
        HtmlRenderShape.CollapsedBorderStrokeShapes? shapes = null,
        HtmlRenderBorderLines.Grid? lines = null) {
        OfficeStrokeDashStyle dash = MapStrokeDashStyle(style);
        OfficeStrokeLineCap cap = style == "dotted" ? OfficeStrokeLineCap.Round : OfficeStrokeLineCap.Butt;
        if (lines != null) lines.Add(source, horizontal, x, y, length, color, width, dash, cap, horizontalBoundaryY);
        else visuals.Add(HtmlRenderShape.CreateCollapsedBorderStroke(horizontal, x, y, length, color, width, dash, cap,
            visuals.Count, source.ToString(), horizontalBoundaryY, shapes));
    }

    private enum CollapsedBorderOrigin {
        Table = 1,
        ColumnGroup = 2,
        Column = 3,
        RowGroup = 4,
        Row = 5,
        Cell = 6
    }

    private readonly struct CollapsedBorderCandidate {
        internal CollapsedBorderCandidate(HtmlRenderBorderSide border, CollapsedBorderOrigin origin, int sourceOrder, int inlineStart, int blockStart) {
            Border = border;
            Origin = origin;
            SourceOrder = sourceOrder;
            InlineStart = inlineStart;
            BlockStart = blockStart;
        }

        internal HtmlRenderBorderSide Border { get; }
        internal CollapsedBorderOrigin Origin { get; }
        internal int SourceOrder { get; }
        internal int InlineStart { get; }
        internal int BlockStart { get; }
    }

    private readonly struct CollapsedColumnGroupRange {
        internal CollapsedColumnGroupRange(int start, int end, HtmlRenderBoxStyle style) {
            Start = start;
            End = end;
            Style = style;
        }

        internal int Start { get; }
        internal int End { get; }
        internal HtmlRenderBoxStyle Style { get; }
    }

    private readonly struct CollapsedBorderKey : IEquatable<CollapsedBorderKey> {
        internal CollapsedBorderKey(bool horizontal, int boundary, int segment) {
            Horizontal = horizontal;
            Boundary = boundary;
            Segment = segment;
        }

        internal bool Horizontal { get; }
        internal int Boundary { get; }
        internal int Segment { get; }

        public bool Equals(CollapsedBorderKey other) => Horizontal == other.Horizontal && Boundary == other.Boundary && Segment == other.Segment;
        public override bool Equals(object? obj) => obj is CollapsedBorderKey other && Equals(other);
        public override int GetHashCode() {
            unchecked {
                int hash = Horizontal ? 1 : 0;
                hash = (hash * 397) ^ Boundary;
                hash = (hash * 397) ^ Segment;
                return hash;
            }
        }
    }
}
