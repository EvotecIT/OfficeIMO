using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly HashSet<IElement> _reportedTallTableTransforms = new();

    /// <summary>
    /// Retains row and content cuts when every overlapping cell can share the source slice.
    /// The active sweep is bounded by the occupied columns; each cell's content is
    /// inspected once rather than walking its visual tree at every later row.
    /// </summary>
    private IReadOnlyList<bool> ResolveRowBreakAvailability(
        IReadOnlyList<TableRowLayout> rows, double spacing, double rowStart, double freshRowCapacity,
        out IReadOnlyList<bool> hasSpanningCellsAfterRows,
        out IReadOnlyList<HtmlRenderBreakRange> safeBreakRanges) {
        var result = new bool[rows.Count];
        var spanning = new bool[rows.Count];
        var active = new List<TableCellCutSafety>();
        var avoidedRows = new int[rows.Count + 1];
        var rowStarts = new double[rows.Count + 1];
        var contentOwnersDelta = new int[rows.Count + 1];
        var spanOwnersDelta = new int[rows.Count + 1];
        int spanOwners = 0;
        int contentOwners = 0;
        int lastRowOfTallSpans = -1;
        var allowed = new List<HtmlRenderBreakRange>();
        var forbidden = new List<HtmlRenderBreakRange>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
            avoidedRows[rowIndex + 1] = avoidedRows[rowIndex] + (rows[rowIndex].Style.AvoidBreakInside ? 1 : 0);
        bool needsCellCutSafety = false;
        for (int i = 0; i < rows.Count; i++) {
            rowStarts[i + 1] = rowStarts[i] + rows[i].Height + spacing;
            if (!needsCellCutSafety) {
                // Without spans, oversized rows or visible tails, no source-interior
                // opportunity can exist anywhere in this table; only row boundaries remain.
                needsCellCutSafety = rows[i].Height + spacing > freshRowCapacity + 0.0001D
                    || rows[i].Cells.Any(cell => cell.RowSpan > 1
                        || cell.Style.OverflowY == "visible"
                            && cell.Inline.PagedPaintExtent > cell.Inline.Height + 0.0001D);
            }
        }
        double rowY = 0D;
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            CheckCancellation();
            TableRowLayout row = rows[rowIndex];
            active.RemoveAll(span => span.LastRow <= rowIndex);
            bool startsAfterSpans = active.Count == 0;
            double firstContentEnd = double.PositiveInfinity;
            if (needsCellCutSafety) row.ReadyVisuals();
            foreach (TableCellLayout cell in row.Cells) if (IsTallSpan(cell, rowIndex)) lastRowOfTallSpans = Math.Max(lastRowOfTallSpans, rowIndex + cell.RowSpan - 1);
            // Beside a cell that no page can hold, the content of a kept row stays together. Its empty box can be cut there,
            // because the lines of the tall cell seldom end where the row does.
            bool keepsContentOnly = row.Style.AvoidBreakInside && rowIndex <= lastRowOfTallSpans;
            foreach (TableCellLayout cell in row.Cells) {
                ChargeLayoutOperation("table rowspan break ownership");
                if (!needsCellCutSafety) continue;
                int lastRow = rowIndex + cell.RowSpan - 1;
                TableCellCutSafety safety = CreateTableCellCutSafety(cell,
                    lastRow, rowY + cell.ContentOffsetY,
                    !row.IsHeader && !row.IsFooter && !IsTransformedTableBox(row.Style) && !IsTransformedTableBox(row.GroupStyle)
                        && (avoidedRows[rowIndex + cell.RowSpan] == avoidedRows[rowIndex]
                            // Rows that are kept whole do not keep a cell whole that no page can hold.
                            || IsTallSpan(cell, rowIndex) || keepsContentOnly && cell.RowSpan == 1));
                if (keepsContentOnly && cell.RowSpan == 1) forbidden.Add(new HtmlRenderBreakRange(safety.ContentY, safety.ContentY + safety.ContentHeight));
                if (safety.UnsafeRanges.Count > 0) firstContentEnd = Math.Min(firstContentEnd, safety.ContentY + safety.UnsafeRanges[0].End);
                if (cell.RowSpan > 1) {
                    active.Add(safety);
                    spanOwnersDelta[rowIndex]++;
                    spanOwnersDelta[lastRow + 1]--;
                }
                if (safety.ContentHeight > 0.0001D) {
                    contentOwnersDelta[rowIndex]++;
                    contentOwnersDelta[lastRow + 1]--;
                }
                if (!safety.Supported) {
                    forbidden.Add(new HtmlRenderBreakRange(rowY,
                        Math.Max(rowStarts[lastRow + 1], safety.ContentY + safety.ContentHeight)));
                } else {
                    foreach (HtmlRenderAvoidBreakRange range in safety.UnsafeRanges) {
                        ChargeLayoutOperation("table content break ranges");
                        forbidden.Add(new HtmlRenderBreakRange(range.Start + safety.ContentY, range.End + safety.ContentY));
                    }
                    // A negative margin can leave visible paint beyond the
                    // row's normal end. Qualify that tail with the same cell
                    // carrier/keep exclusions, without enlarging the row.
                    if (cell.Style.OverflowY == "visible" && !row.Style.AvoidBreakInside
                        && row.GroupStyle?.AvoidBreakInside != true
                        && cell.Inline.PagedPaintExtent > cell.Inline.Height + 0.0001D) {
                        double tailStart = Math.Max(rowStarts[lastRow + 1], safety.ContentY + cell.Inline.Height);
                        double tailEnd = safety.ContentY + safety.ContentHeight;
                        if (tailEnd > tailStart + 0.0001D) {
                            ChargeLayoutOperation("table visible content tail cuts");
                            allowed.Add(new HtmlRenderBreakRange(tailStart, tailEnd));
                        }
                    }
                }
            }
            if (needsCellCutSafety) row.ReleaseVisuals();
            // A page never takes only the padding above the first lines of a row. The row starts on the next page instead.
            if (startsAfterSpans && firstContentEnd <= rowY + freshRowCapacity) forbidden.Add(new HtmlRenderBreakRange(rowY, firstContentEnd));
            contentOwners += contentOwnersDelta[rowIndex];
            spanOwners += spanOwnersDelta[rowIndex];
            // Empty rows retain their existing discrete boundary. Splitting a
            // background-only row can detach it from a deferred neighboring float.
            // Prefer the existing boundary of an ordinary row that fits a
            // fresh body slot. Native pagination leaves that row whole; spans
            // and oversized rows need source-interior progress instead.
            if (contentOwners > 0 && (spanOwners > 0 || row.Height + spacing > freshRowCapacity + 0.0001D)
                && !row.IsHeader && !row.IsFooter
                && (!row.Style.AvoidBreakInside || keepsContentOnly) && row.GroupStyle?.AvoidBreakInside != true)
                allowed.Add(new HtmlRenderBreakRange(rowY, rowY + row.Height + spacing));

            rowY += row.Height + spacing;
            spanning[rowIndex] = active.Count > 0;
            bool safe = true;
            foreach (TableCellCutSafety span in active) {
                ChargeLayoutOperation("table active rowspan cuts");
                if (!IsSafeTableCellCut(span, rowY)) {
                    safe = false;
                    break;
                }
            }
            result[rowIndex] = safe;
        }

        for (int rowIndex = 0; rowIndex + 1 < rows.Count; rowIndex++) {
            TableRowLayout current = rows[rowIndex];
            TableRowLayout next = rows[rowIndex + 1];
            if (current.Style.AvoidBreakAfter || next.Style.AvoidBreakBefore) {
                result[rowIndex] = false;
                // A sibling-supplied interior opportunity must not bypass the
                // same keep-with-next contract as an ordinary row boundary.
                forbidden.Add(new HtmlRenderBreakRange(rowStarts[rowIndex], rowStarts[rowIndex + 2]));
            }
            if (current.GroupElement != null
                && ReferenceEquals(current.GroupElement, next.GroupElement)
                && (current.GroupStyle?.AvoidBreakInside == true || IsTransformedTableBox(current.GroupStyle))) result[rowIndex] = false;
        }
        safeBreakRanges = HtmlRenderBreakRange.Exclude(allowed, forbidden)
            .Select(range => range.Translate(rowStart)).ToArray();
        hasSpanningCellsAfterRows = spanning;
        return result;

        bool IsTallSpan(TableCellLayout cell, int row) => cell.RowSpan > 1
            && rowStarts[row + cell.RowSpan] - rowStarts[row] - spacing > freshRowCapacity + 0.0001D;
    }

    private static bool IsTransformedTableBox(HtmlRenderBoxStyle? style) => style != null && style.UsedTransform != "none";

    private static bool HasTransformedPaint(TableRowLayout row) => IsTransformedTableBox(row.Style) || IsTransformedTableBox(row.GroupStyle)
        || row.Cells.Any(cell => IsTransformedTableBox(cell.Style));

    /// <summary>
    /// A transformed cell, row or row group stays whole, because a page would otherwise cut its content where it stood before
    /// the transform. One that is taller than a page has to be cut, so its text is kept and the transform is left out.
    /// </summary>
    private void LeaveOutTransformsOfTallTableBoxes(IReadOnlyList<TableRowLayout> rows, double spacing, double bodyCapacity) {
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            CheckCancellation();
            TableRowLayout row = rows[rowIndex];
            if (!HasTransformedPaint(row)) continue;
            // Body rows share the page with repeated headers and footers.
            double capacity = row.IsHeader || row.IsFooter ? _activePageGeometry.ContentHeight : bodyCapacity;
            if (IsTransformedTableBox(row.GroupStyle)) {
                int end = rowIndex;
                double height = 0D;
                while (end < rows.Count && ReferenceEquals(rows[end].GroupElement, row.GroupElement)) height += rows[end++].Height + spacing;
                HtmlRenderBoxStyle? plain = height > capacity + 0.0001D ? WithoutTransform(row.GroupStyle!, row.GroupElement!) : null;
                if (plain != null) for (int index = rowIndex; index < end; index++) rows[index].GroupStyle = plain;
            }
            bool rowIsTall = row.Height > capacity + 0.0001D;
            foreach (TableCellLayout cell in row.Cells) {
                double height = Math.Max(GetSpanningHeight(rows, rowIndex, cell.RowSpan, spacing), cell.ContentOffsetY + cell.Inline.PagedPaintExtent);
                if (height <= capacity + 0.0001D) continue;
                rowIsTall = true;
                if (IsTransformedTableBox(cell.Style)) cell.Style = WithoutTransform(cell.Style, cell.Element);
            }
            if (rowIsTall && IsTransformedTableBox(row.Style)) row.Style = WithoutTransform(row.Style, row.Element);
        }

        HtmlRenderBoxStyle WithoutTransform(HtmlRenderBoxStyle style, IElement element) {
            string source = HtmlRenderStyleResolver.DescribeSource(element);
            if (_reportedTallTableTransforms.Add(element)) {
                _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TransformValueUnsupported,
                    "The CSS transform of a table cell, row or row group taller than a page was left out.", OfficeDiagnosticSeverity.Warning,
                    source, "transform=" + style.UsedTransform, OfficeConversionLossKind.Omission);
            }
            HtmlRenderBoxStyle plain = style.Clone();
            plain.TransformAppliesToBox = false;
            return plain;
        }
    }

    /// <summary>
    /// A cell, row or row group that asks not to be divided but is taller than a page is divided like any other.
    /// Returns the rows that these boxes cover, because browsers put them at the top of a page first.
    /// </summary>
    private IReadOnlyList<(int Start, int End)> DivideKeepsOfTallTableBoxes(IReadOnlyList<TableRowLayout> rows, double spacing, double capacity) {
        var boxes = new List<(int Start, int End)>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            CheckCancellation();
            TableRowLayout row = rows[rowIndex];
            if (row.IsHeader || row.IsFooter) continue;
            int boxEnd = rowIndex;
            if (row.GroupStyle?.AvoidBreakInside == true && (rowIndex == 0 || !ReferenceEquals(rows[rowIndex - 1].GroupElement, row.GroupElement))) {
                int end = rowIndex;
                double height = -spacing;
                while (end < rows.Count && ReferenceEquals(rows[end].GroupElement, row.GroupElement)) height += rows[end++].Height + spacing;
                if (height > capacity + 0.0001D) {
                    HtmlRenderBoxStyle divided = Divide(row.GroupStyle);
                    for (int index = rowIndex; index < end; index++) rows[index].GroupStyle = divided;
                    boxEnd = end;
                }
            }
            if (row.Style.AvoidBreakInside && row.Height > capacity + 0.0001D) {
                row.Style = Divide(row.Style);
                boxEnd = Math.Max(boxEnd, rowIndex + 1);
            }
            foreach (TableCellLayout cell in row.Cells) {
                if (!cell.Style.AvoidBreakInside || GetSpanningHeight(rows, rowIndex, cell.RowSpan, spacing) <= capacity + 0.0001D) continue;
                cell.Style = Divide(cell.Style);
                boxEnd = Math.Max(boxEnd, rowIndex + cell.RowSpan);
            }
            if (boxEnd > rowIndex) boxes.Add((rowIndex, boxEnd));
        }
        return boxes;

        static HtmlRenderBoxStyle Divide(HtmlRenderBoxStyle style) {
            HtmlRenderBoxStyle divided = style.Clone();
            divided.AvoidBreakInside = false;
            divided.AvoidBreakInsideScope = HtmlFragmentationScope.None;
            return divided;
        }
    }

    /// <summary>Lets a page end within a tall box only when the box is at the top of that page.</summary>
    private static IReadOnlyList<HtmlRenderAvoidBreakRange> ResolveTallTableKeepRanges(IReadOnlyList<(int Start, int End)> boxes,
        IReadOnlyList<TableRowLayout> rows, double spacing, double rowStart, IReadOnlyList<bool> canBreakAfterRows,
        IReadOnlyList<bool> hasSpanningCellsAfterRows) {
        if (boxes.Count == 0) return Array.Empty<HtmlRenderAvoidBreakRange>();
        var tops = new double[rows.Count + 1];
        tops[0] = rowStart;
        for (int index = 0; index < rows.Count; index++) tops[index + 1] = tops[index] + rows[index].Height + spacing;
        // A header alone on a page would not bring the box to the top of the next one.
        return boxes.Where(box => box.Start > 0 && !rows[box.Start - 1].IsHeader && canBreakAfterRows[box.Start - 1] && !hasSpanningCellsAfterRows[box.Start - 1])
            .Select(box => new HtmlRenderAvoidBreakRange(tops[box.Start], tops[box.End], Scope: HtmlFragmentationScope.Page) { StartsPage = true })
            .ToArray();
    }

    private TableCellCutSafety CreateTableCellCutSafety(
        TableCellLayout cell, int lastRow, double contentY, bool ordinaryBody) {
        var ranges = new List<HtmlRenderAvoidBreakRange>(cell.Inline.AvoidBreakRanges
            .Where(range => (range.Scope & HtmlFragmentationScope.Page) != 0));
        bool supported = ordinaryBody && !cell.Style.AvoidBreakInside && !IsTransformedTableBox(cell.Style) && !IsVerticalWritingMode(cell.Style.WritingMode);
        if (!supported) return new TableCellCutSafety(lastRow, contentY, cell.Inline.PagedPaintExtent,
            cell.Inline.BreakOffsets, Array.Empty<HtmlRenderAvoidBreakRange>(), false);
        foreach (HtmlRenderVisual visual in cell.Visuals) Collect(visual);
        if (cell.Style.OverflowY != "visible") {
            // Source text and links remain retained under the cell's paint clip.
            // Their hidden carriers must not reserve pages beyond that same edge.
            CheckCancellation();
            ChargeLayoutOperations(ranges.Count, "table clipped content carrier ranges");
            ranges = ranges.Where(range => range.Start < cell.Inline.PagedPaintExtent
                    && range.End > 0D)
                .Select(range => new HtmlRenderAvoidBreakRange(Math.Max(0D, range.Start),
                    Math.Min(cell.Inline.PagedPaintExtent, range.End), range.Soft, range.Scope)).ToList();
        }
        var merged = new List<HtmlRenderAvoidBreakRange>();
        foreach (HtmlRenderAvoidBreakRange range in ranges.OrderBy(range => range.Start).ThenBy(range => range.End)) {
            ChargeLayoutOperation("table rowspan cut ranges");
            // Adjacent line carriers share a legal endpoint. Merge overlapping
            // ranges only, so that endpoint remains available to the row cut.
            if (merged.Count > 0 && range.Start < merged[merged.Count - 1].End - 0.0001D) {
                HtmlRenderAvoidBreakRange previous = merged[merged.Count - 1];
                merged[merged.Count - 1] = previous.WithEnd(Math.Max(previous.End, range.End));
            } else {
                merged.Add(range);
            }
        }
        return new TableCellCutSafety(lastRow, contentY, cell.Inline.PagedPaintExtent,
            cell.Inline.BreakOffsets, merged, supported);

        void Collect(HtmlRenderVisual visual) {
            CheckCancellation();
            ChargeLayoutOperation("table rowspan content carriers");
            if (visual is HtmlRenderEffectGroup effect && !effect.Transform.Equals(OfficeTransform.Identity)) {
                // Transformed content needs its own painted-coordinate qualification.
                // Keep the previous cohesive-span boundary for this source cell.
                supported = false;
                return;
            }
            if (visual is HtmlRenderSemanticGroup table && IsTableFormattingGroup(table)) {
                // Flattening cell blocks does not make the nested table's repeat
                // reservations part of this table. Keep that nested table whole.
                ranges.Add(new HtmlRenderAvoidBreakRange(table.LayoutY,
                    Math.Max(table.LayoutY + table.LayoutHeight, MaximumScrollBottom(table.Visuals))));
                return;
            }
            if (GetGroupChildren(visual) is { } children) {
                foreach (HtmlRenderVisual child in children) Collect(child);
                return;
            }
            if (visual is HtmlRenderShape { IsAtomicReplacedPlaceholder: false }
                || visual is HtmlRenderAnchorFragment
                || visual is HtmlRenderBookmarkAnchor
                || visual is HtmlRenderNamedDestination
                || visual is HtmlRenderLayoutBox) return;
            // Text uses its used line carrier, not its glyph ink or CSS leading.
            // Images, drawings, form controls and other replaced leaves stay whole.
            ranges.Add(new HtmlRenderAvoidBreakRange(visual.LayoutY, visual.LayoutY + visual.LayoutHeight));
        }
    }

    private static bool IsSafeTableCellCut(TableCellCutSafety span, double rowEnd) {
        if (!span.Supported) return false;
        double relative = rowEnd - span.ContentY;
        if (relative > 0.0001D && relative < span.ContentHeight - 0.0001D) {
            int next = UpperBound(span.BreakOffsets, relative + 0.0001D);
            if (next == 0 || Math.Abs(span.BreakOffsets[next - 1] - relative) > 0.0001D) return false;
        }
        int low = 0;
        int high = span.UnsafeRanges.Count;
        while (low < high) {
            int middle = low + ((high - low) >> 1);
            if (span.UnsafeRanges[middle].Start < relative - 0.0001D) low = middle + 1;
            else high = middle;
        }
        return low == 0 || relative >= span.UnsafeRanges[low - 1].End - 0.0001D;
    }

    private static bool HasTableContentCutsInRow(IReadOnlyList<HtmlRenderBreakRange> ranges, double rowY, double height) {
        int low = 0, high = ranges.Count;
        while (low < high) {
            int middle = low + ((high - low) >> 1);
            if (ranges[middle].Start < rowY + height - 0.0001D) low = middle + 1;
            else high = middle;
        }
        return low > 0 && ranges[low - 1].End > rowY + 0.0001D;
    }

    /// <summary>Projects the cell's paragraph constraints into the shared table source coordinates.</summary>
    private void AppendTableCellLineBreakGroups(
        ICollection<HtmlRenderLineBreakGroup> groups, TableCellLayout cell, double contentY) {
        IReadOnlyList<HtmlRenderLineBreakGroup> source = cell.Inline.LineBreakGroups;
        if (source.Count == 0 && cell.Inline.LineBreakOffsets.Count > 0) {
            // Ordinary inline construction leaves default paragraph grouping to
            // its block owner. A table cell supplies that owner here.
            source = new[] { new HtmlRenderLineBreakGroup(
                cell.Inline.LineBreakOffsets.Where(offset => offset < cell.Inline.Height - 0.0001D),
                cell.Style.Orphans, cell.Style.Widows,
                hasImplicitFinalLine: cell.Inline.LineBreakOffsets.Any(offset => Math.Abs(offset - cell.Inline.Height) <= 0.0001D),
                end: cell.Inline.Height) };
        }
        foreach (HtmlRenderLineBreakGroup group in source) {
            ChargeLayoutOperations((long)group.Offsets.Count + 1L, "table rowspan paragraph constraints");
            HtmlRenderLineBreakGroup projected = group;
            if (!group.HasImplicitFinalLine && group.Offsets.Count > 0
                && cell.Inline.PagedPaintExtent > cell.Inline.Height + 0.0001D
                && group.End > cell.Inline.Height + 0.0001D
                && group.End <= cell.Inline.PagedPaintExtent + 0.0001D
                && Math.Abs(group.Offsets[group.Offsets.Count - 1] - group.End) <= 0.0001D) {
                // The content's final line is complete even when the box's
                // background continues beyond the row's normal end. Retain that
                // paint tail without requiring widows after a finished paragraph.
                projected = new HtmlRenderLineBreakGroup(group.Offsets.Take(group.Offsets.Count - 1),
                    group.Orphans, group.Widows, hasImplicitFinalLine: true, group.Start, group.End,
                    checkInteriorBreaks: true, finalLineMarginBreak: group.FinalLineMarginBreak);
            }
            groups.Add(projected.WithInteriorBreaks().Translate(contentY));
        }
    }

    private sealed record TableCellCutSafety(
        int LastRow, double ContentY, double ContentHeight, IReadOnlyList<double> BreakOffsets,
        IReadOnlyList<HtmlRenderAvoidBreakRange> UnsafeRanges, bool Supported);

    // Rows up to a quarter of a fresh page body stay whole, as print layouts keep short rows together.
    private const double TallTableRowPageFraction = 0.25D;

    private static bool IsTallTableRow(TableRowLayout row, double freshRowCapacity) =>
        freshRowCapacity <= 0.0001D || row.Height > freshRowCapacity * TallTableRowPageFraction;

    private static void AddTableRowInternalBreakOffsets(ICollection<double> breakOffsets, TableRowLayout row, double rowY) {
        var candidates = new SortedSet<double>();
        foreach (TableCellLayout cell in row.Cells) {
            double contentTop = cell.ContentOffsetY;
            foreach (double offset in cell.Inline.BreakOffsets) {
                // These offsets already end actual laid-out lines. Subtracting
                // computed CSS leading can discard the penultimate line when
                // its selected font has a different used normal advance.
                if (offset < cell.Inline.Height - 0.0001D) candidates.Add(contentTop + offset);
            }
        }

        foreach (double candidate in candidates) {
            bool safeForEveryCell = true;
            foreach (TableCellLayout cell in row.Cells) {
                double contentTop = cell.ContentOffsetY;
                double relative = candidate - contentTop;
                if (relative <= 0.0001D) continue;
                if (relative >= cell.Inline.Height - 0.0001D) continue;
                if (!cell.Inline.BreakOffsets.Any(offset => Math.Abs(offset - relative) <= 0.0001D)) {
                    safeForEveryCell = false;
                    break;
                }
            }
            if (safeForEveryCell && candidate > 0.0001D && candidate < row.Height - 0.0001D) {
                breakOffsets.Add(rowY + candidate);
            }
        }
    }
}
