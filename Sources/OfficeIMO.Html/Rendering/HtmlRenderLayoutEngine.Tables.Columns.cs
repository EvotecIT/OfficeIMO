using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private IReadOnlyList<double> ResolveTableColumnWidths(IReadOnlyList<TableFormattingRow> rows, IElement table, int columnCount, double contentWidth, double captionMinimumWidth, HtmlRenderBoxStyle tableStyle, int depth, CollapsedTableBorderLayout? collapsedBorders, out double usedWidth) {
        if (tableStyle.TableLayout == "fixed") {
            return ResolveFixedTableColumnWidths(rows, table, columnCount, contentWidth, tableStyle, collapsedBorders, out usedWidth);
        }

        ResolveAutoTableColumnContributions(rows, table, columnCount, contentWidth, tableStyle, depth, collapsedBorders,
            out double[] minimums, out double[] preferred, out bool[] authoredWidths, out double[] percentages);
        double minimumAllowed = tableStyle.MinWidth.HasValue
            ? Math.Max(0.01D, tableStyle.MinWidth.Value - (tableStyle.BorderBox ? tableStyle.HorizontalInsets : 0D))
            : 0.01D;
        minimumAllowed = Math.Max(minimumAllowed, captionMinimumWidth);
        usedWidth = tableStyle.ExplicitWidth.HasValue
            ? contentWidth
            : Math.Min(contentWidth, Math.Max(minimumAllowed, ResolvePreferredColumnTotal(table, preferred, percentages)));
        // Widths of cells and columns are requests. Only the content keeps a table from being narrower.
        usedWidth = Math.Max(usedWidth, minimums.Sum());
        return AllocateAutoColumnWidths(minimums, preferred, authoredWidths, percentages, usedWidth);
    }

    /// <summary>The width in which every column has its preferred width while the percentages keep their share of the table.</summary>
    private double ResolvePreferredColumnTotal(IElement table, IReadOnlyList<double> preferred, IReadOnlyList<double> percentages) {
        double total = preferred.Sum();
        double share = percentages.Sum();
        if (share <= 0D || IsInsideTableCellOrItem(table)) return total;
        double others = 0D;
        for (int index = 0; index < preferred.Count; index++) {
            if (percentages[index] > 0D) total = Math.Max(total, preferred[index] / percentages[index]);
            else others += preferred[index];
        }
        // Other columns beside a full 100% never reach their width, so the table takes all the width there is.
        return others <= 0D ? total : share >= 1D - 0.0001D ? MaximumTableWidth : Math.Min(MaximumTableWidth, Math.Max(total, others / (1D - share)));
    }

    private const double MaximumTableWidth = 1000000D;

    /// <summary>Browsers do not widen a table for its percentages inside a cell or an item of a flex or grid container.</summary>
    private bool IsInsideTableCellOrItem(IElement table) {
        for (IElement? parent = table.ParentElement; parent != null; parent = parent.ParentElement) {
            string display = HtmlRenderStyleResolver.ResolveDisplay(parent,
                _computedStyles.Elements.TryGetValue(parent, out HtmlComputedStyle? computed) ? computed.GetValue("display") : string.Empty);
            if (display is "table-cell" or "flex" or "inline-flex" or "grid" or "inline-grid") return true;
        }
        return false;
    }

    /// <summary>Collects column constraints once for both table layout and non-paint intrinsic sizing.</summary>
    private void ResolveAutoTableColumnContributions(IReadOnlyList<TableFormattingRow> rows, IElement table,
        int columnCount, double contentWidth, HtmlRenderBoxStyle tableStyle, int depth, CollapsedTableBorderLayout? collapsedBorders,
        out double[] minimums, out double[] preferred, out bool[] authoredWidths, out double[] percentages) {
        minimums = new double[columnCount];
        preferred = new double[columnCount];
        authoredWidths = new bool[columnCount];
        percentages = new double[columnCount];
        // A column width is a request like the width of a cell and does not keep the column from being narrower.
        ApplyDeclaredColumnWidths(table, contentWidth, tableStyle, new double[columnCount], preferred, authoredWidths, percentageRequests: percentages);
        for (int index = 0; index < columnCount; index++) if (percentages[index] > 0D) preferred[index] = 0D;
        var spanningContent = new List<(int Column, int Span, double Minimum, double Preferred, bool Authored)>();
        var spanningPercentages = new List<(int Column, int Span, double Percentage)>();
        var occupancy = new int[columnCount];
        var usedStyles = new UsedTableCellStyles();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            int column = 0;
            foreach (TableFormattingCell cell in rows[rowIndex].Cells) {
                int requestedSpan = Math.Min(cell.ColumnSpan, columnCount);
                column = FindAvailableColumn(occupancy, column, requestedSpan);
                if (column >= columnCount) break;
                int span = Math.Max(1, Math.Min(requestedSpan, columnCount - column));
                // Intrinsic measurement reads the cell's used border insets, including the vertical ones
                // behind a border-box height. A cell whose fallback or collapsed insets change its style gets
                // a copy with them applied; any other cell is measured with its unchanged shared style.
                HtmlRenderBoxStyle cellStyle = ReadFormattingCellStyle(cell, contentWidth);
                HtmlRenderBorderInsets collapsedInsets = default;
                bool hasCollapsedInsets = collapsedBorders != null && collapsedBorders.Cells.TryGetInsets(cell, out collapsedInsets);
                if (hasCollapsedInsets) cellStyle = usedStyles.Get(cellStyle, collapsedInsets);
                if (span == 1 && cellStyle.ExplicitWidth.HasValue) {
                    if (cellStyle.ExplicitWidthUsesPercentage) {
                        percentages[column] = Math.Max(percentages[column], cellStyle.ExplicitWidth.Value / Math.Max(0.01D, contentWidth));
                    } else if (!authoredWidths[column]) {
                        // A width of one cell decides for the whole column, whatever the other cells would like.
                        authoredWidths[column] = true;
                        preferred[column] = 0D;
                    }
                }
                ResolveTableCellIntrinsicWidths(cell, cellStyle, contentWidth, depth, out double minimum, out double maximum);
                if (span == 1) {
                    minimums[column] = Math.Max(minimums[column], minimum);
                    if (!authoredWidths[column] || cellStyle.ExplicitWidth.HasValue && !cellStyle.ExplicitWidthUsesPercentage)
                        preferred[column] = Math.Max(preferred[column], maximum);
                } else {
                    if (cellStyle.ExplicitWidthUsesPercentage && cellStyle.ExplicitWidth.HasValue) {
                        spanningPercentages.Add((column, span,
                            cellStyle.ExplicitWidth.Value / Math.Max(0.01D, contentWidth)));
                    }
                    spanningContent.Add((column, span, minimum, maximum, cellStyle.ExplicitWidth.HasValue));
                }
                int rowSpan = ReadRowSpan(cell.RowSpan, rows, rowIndex);
                for (int occupied = column; occupied < column + span; occupied++) occupancy[occupied] = Math.Max(occupancy[occupied], rowSpan);
                column += span;
            }
            DecrementOccupancy(occupancy);
        }
        ApplyTableSpanningPercentageWidths(percentages, preferred, spanningPercentages);
        double spacing = tableStyle.BorderCollapse == "collapse" ? 0D : tableStyle.BorderSpacingX;
        ApplyTableSpanningContentWidths(minimums, preferred, spanningContent, spacing, authoredWidths, percentages);
        for (int index = 0; index < columnCount; index++) preferred[index] = Math.Max(preferred[index], minimums[index]);
    }

    /// <summary>Keeps specialized image and native control sizing ahead of authored table display, matching element layout.</summary>
    private static bool UsesTableIntrinsicSizing(IElement element, HtmlRenderBoxStyle style) =>
        style.Display is "table" or "inline-table"
        && !IsReplacedImageElement(element)
        && (!IsFormControlElement(element.LocalName) || UsesButtonChildLayout(element));

    /// <summary>Measures a table as one atomic box using source columns, without painting or feeding layout widths back into measurement.</summary>
    private (double Minimum, double Maximum) ResolveIntrinsicTableOuterWidths(IElement table,
        HtmlRenderBoxStyle style, double availableWidth, int depth) =>
        ResolveNestedWidths(NestedMeasurementKind.TableOuterWidths, table, availableWidth, style, depth, 0,
            (Engine: this, table, style, availableWidth, depth),
            static call => call.Engine.ResolveIntrinsicTableOuterWidthsCore(call.table, call.style, call.availableWidth, call.depth));

    private (double Minimum, double Maximum) ResolveIntrinsicTableOuterWidthsCore(IElement table,
        HtmlRenderBoxStyle style, double availableWidth, int depth) {
        EnsureDepth(depth, table);
        style = _styleResolver.ResolveIntrinsicMeasurementStyle(table, style).Clone();
        PrepareTableBoxStyleForSizing(style);
        if (style.TableLayout == "fixed" && style.ExplicitWidth.HasValue && !style.ExplicitWidthUsesPercentage) {
            double fixedWidth = ResolveFixedTableIntrinsicOuterWidth(table, style, availableWidth, depth);
            return (fixedWidth, fixedWidth);
        }
        TableFormattingStructure formatting = BuildTableFormattingStructure(table, availableWidth, style, depth);
        int columnCount = Math.Max(DetermineColumnCount(formatting.SizingRows), DetermineDeclaredColumnCount(table));
        CollapsedTableBorderLayout? collapsedBorders = ResolveCollapsedTableBorderLayout(table, style,
            formatting.SizingRows, columnCount, availableWidth);
        if (collapsedBorders != null) style.TableCollapsedBorderInsets = collapsedBorders.TableInsets;
        double captionMinimum = Math.Max(0D, MeasureTableCaptionMinimumWidth(formatting.Caption, availableWidth, style) - style.HorizontalInsets);
        double minimum = captionMinimum;
        double maximum = captionMinimum;
        if (columnCount > 0) {
            ResolveAutoTableColumnContributions(formatting.SizingRows, table, columnCount, availableWidth, style, depth, collapsedBorders,
                out double[] minimums, out double[] preferred, out _, out double[] percentages);
            double spacing = style.BorderCollapse == "collapse" ? 0D : style.BorderSpacingX * (columnCount + 1);
            minimum = Math.Max(minimum, minimums.Sum() + spacing);
            maximum = Math.Max(maximum, ResolvePreferredColumnTotal(table, preferred, percentages) + spacing);
        }
        // An auto-layout table cannot shrink below its columns and caption,
        // even when width or max-width requests a smaller box.
        double floor = minimum + style.HorizontalInsets + style.MarginLeft + style.MarginRight;
        if (!HasUnresolvedIntrinsicWidths(style) && TryResolveDefiniteIntrinsicBoxContribution(style, out double definite)) {
            double outer = Math.Max(floor, definite);
            return (outer, outer);
        }
        var measured = style.HasIntrinsicWidths
            ? ResolveIntrinsicWidthContributions(style, minimum, maximum, availableWidth)
            : (ResolveGridMeasuredContribution(style, minimum), ResolveGridMeasuredContribution(style, maximum));
        return (Math.Max(floor, measured.Item1), Math.Max(floor, measured.Item2));
    }

    private double MeasureTableCaptionMinimumWidth(IElement? caption, double containingWidth, HtmlRenderBoxStyle tableStyle) {
        if (caption == null) return 0D;
        HtmlRenderBoxStyle captionStyle = _styleResolver.Resolve(caption, containingWidth, tableStyle);
        if (captionStyle.Display == "none") return 0D;
        IReadOnlyList<IntrinsicTextRun> runs = ResolveInFlowIntrinsicTextRuns(
            new FlexItem(caption, captionStyle, 0), containingWidth, includeDescendantInsets: true);
        double minimum = MeasureMinContentRuns(runs) + captionStyle.HorizontalInsets;
        if (captionStyle.ExplicitWidth.HasValue && !captionStyle.ExplicitWidthUsesPercentage) {
            minimum = Math.Max(minimum, captionStyle.ExplicitWidth.Value
                + (captionStyle.BorderBox ? 0D : captionStyle.HorizontalInsets));
        }
        return minimum + captionStyle.MarginLeft + captionStyle.MarginRight;
    }

    private void ApplyDeclaredColumnWidths(IElement table, double contentWidth, HtmlRenderBoxStyle tableStyle, double[] minimums, double[] preferred, bool[]? authoredWidths = null, bool[]? declaredWidths = null, bool[]? percentageWidths = null, double[]? percentageRequests = null) {
        int column = 0;
        foreach (IElement element in table.QuerySelectorAll("col").Where(candidate => BelongsToTableColumn(candidate, table))) {
            int span = Math.Min(ReadSpan(element.GetAttribute("span"), minimums.Length), minimums.Length - column);
            if (span <= 0) break;
            HtmlRenderBoxStyle style = _styleResolver.Resolve(element, contentWidth, tableStyle);
            if (style.ExplicitWidth.HasValue) {
                // Column width hints describe the track; column borders enter
                // the shared collapsed edges rather than enlarging that hint.
                double width = Math.Max(1D, style.ExplicitWidth.Value);
                for (int offset = 0; offset < span; offset++) {
                    // A col span repeats this column's declaration; unlike a
                    // cell colspan, its width is not shared across the tracks.
                    minimums[column + offset] = Math.Max(minimums[column + offset], width);
                    preferred[column + offset] = Math.Max(preferred[column + offset], width);
                    if (authoredWidths != null && !style.ExplicitWidthUsesPercentage) authoredWidths[column + offset] = true;
                    if (declaredWidths != null) declaredWidths[column + offset] = true;
                    if (percentageWidths != null) percentageWidths[column + offset] = style.ExplicitWidthUsesPercentage;
                    if (percentageRequests != null && style.ExplicitWidthUsesPercentage) {
                        percentageRequests[column + offset] = Math.Max(percentageRequests[column + offset], style.ExplicitWidth.Value / Math.Max(0.01D, contentWidth));
                    }
                }
            }
            column += span;
            if (column >= minimums.Length) break;
        }
    }

    private void ResolveTableCellIntrinsicWidths(TableFormattingCell cell, HtmlRenderBoxStyle style, double containingWidth,
        int depth, out double minimum, out double preferred) {
        IReadOnlyList<IntrinsicTextRun> runs = IsVerticalWritingMode(style.WritingMode)
            ? new[] { IntrinsicTextRun.Replaced(MeasureVerticalCellWidth(cell, containingWidth, style, depth), style) }
            : ResolveTableContentRuns(cell.Element, cell.Nodes, cell.GeneratedBefore, cell.GeneratedAfter, style, containingWidth, depth);
        double insets = style.HorizontalInsets;
        // Empty content contributes only its authored edges, not a synthetic pixel.
        minimum = Math.Max(0D, (runs.Count == 0 ? 0D : MeasureMinContentRuns(runs)) + insets);
        preferred = Math.Max(minimum, (runs.Count == 0 ? 0D : MeasureMaxContentRuns(runs)) + insets);
        double Outer(double width) => Math.Max(insets, width + (style.BorderBox ? 0D : insets));
        // A width replaces the width of the longest line, so that the text of a narrower cell wraps.
        if (style.ExplicitWidth.HasValue && !style.ExplicitWidthUsesPercentage) preferred = Outer(style.ExplicitWidth.Value);
        if (style.MaxWidth.HasValue && !style.MaxWidthUsesPercentage) preferred = Math.Min(preferred, Outer(style.MaxWidth.Value));
        if (style.MinWidth.HasValue) minimum = Math.Max(minimum, Outer(style.MinWidth.Value));
        preferred = Math.Max(preferred, minimum);
    }

    private IReadOnlyList<IntrinsicTextRun> ResolveTableContentRuns(IElement element, IReadOnlyList<INode>? nodes,
        bool generatedBefore, bool generatedAfter, HtmlRenderBoxStyle style, double containingWidth, int depth) {
        if (nodes == null) {
            return ResolveInFlowIntrinsicTextRuns(new FlexItem(element, style, 0), containingWidth, depth, includeDescendantInsets: true);
        }
        var rawRuns = new List<IntrinsicTextRun>();
        bool generated = generatedBefore || generatedAfter;
        if (generated) rawRuns.Add(IntrinsicTextRun.ParagraphStart(style, element, containingWidth));
        if (generatedBefore) AppendGeneratedIntrinsicText(element, HtmlPseudoElementKind.Before, style, containingWidth, rawRuns);
        AppendInFlowIntrinsicTextRuns(element, style, containingWidth, depth, rawRuns,
            includeDescendantInsets: true, startsParagraph: !generated, sourceNodes: nodes);
        if (generatedAfter) AppendGeneratedIntrinsicText(element, HtmlPseudoElementKind.After, style, containingWidth, rawRuns);
        return NormalizeIntrinsicTextRuns(rawRuns);
    }

    /// <summary>Fits the columns into a width: content first, then percentages, then lengths, then the width of the longest lines.</summary>
    private static double[] AllocateAutoColumnWidths(double[] minimums, double[] preferred,
        bool[] authored, double[] percentages, double requestedWidth) {
        double width = Math.Max(requestedWidth, minimums.Sum());
        double[] prior = minimums;
        for (int stage = 0; stage < 3; stage++) {
            var next = new double[minimums.Length];
            for (int index = 0; index < next.Length; index++) {
                next[index] = percentages[index] > 0D ? Math.Max(minimums[index], percentages[index] * width)
                    : stage == 2 || stage == 1 && authored[index] ? Math.Max(minimums[index], preferred[index])
                    : minimums[index];
            }
            double priorTotal = prior.Sum();
            double nextTotal = next.Sum();
            if (nextTotal >= width) {
                double progress = nextTotal > priorTotal ? (width - priorTotal) / (nextTotal - priorTotal) : 0D;
                for (int index = 0; index < next.Length; index++) next[index] = prior[index] + (next[index] - prior[index]) * progress;
                return next;
            }
            prior = next;
        }
        GrowAutoColumns(prior, authored, percentages, width);
        return prior;
    }

    /// <summary>Gives the space that is left to the columns without a width, then to those with a length, then to percentages.</summary>
    private static void GrowAutoColumns(double[] widths, bool[] authored, double[] percentages, double totalWidth) {
        int[] automatic = Enumerable.Range(0, widths.Length).Where(index => percentages[index] <= 0D && !authored[index]).ToArray();
        int[] lengths = Enumerable.Range(0, widths.Length).Where(index => percentages[index] <= 0D && authored[index]).ToArray();
        int[] columns = automatic.Length > 0 ? automatic : lengths.Length > 0 ? lengths : Enumerable.Range(0, widths.Length).ToArray();
        IReadOnlyList<double> weights = automatic.Length + lengths.Length > 0 ? widths.ToArray() : percentages;
        double extra = Math.Max(0D, totalWidth - widths.Sum());
        double weight = columns.Sum(index => weights[index]);
        foreach (int index in columns) widths[index] += extra * (weight > 0D ? weights[index] / weight : 1D / columns.Length);
        NormalizeColumnWidthTotal(widths, totalWidth, allowZeroWidth: true);
    }

    private static void NormalizeColumnWidthTotal(double[] widths, double totalWidth, bool allowZeroWidth = false) {
        if (widths.Length == 0) return;
        widths[widths.Length - 1] += totalWidth - widths.Sum();
        widths[widths.Length - 1] = Math.Max(allowZeroWidth ? 0D : 0.01D, widths[widths.Length - 1]);
    }

    private static double[] CreateColumnOffsets(IReadOnlyList<double> widths) {
        var offsets = new double[widths.Count];
        for (int index = 1; index < offsets.Length; index++) offsets[index] = offsets[index - 1] + widths[index - 1];
        return offsets;
    }

    private static double SumColumnWidths(IReadOnlyList<double> widths, int start, int count) {
        double result = 0D;
        for (int index = start; index < start + count && index < widths.Count; index++) result += widths[index];
        return result;
    }

    private int DetermineDeclaredColumnCount(IElement table) {
        long count = 0;
        foreach (IElement element in table.QuerySelectorAll("col").Where(candidate => BelongsToTableColumn(candidate, table))) {
            count += ReadSpan(element.GetAttribute("span"), 1000);
            EnsureTableColumnLimit(count);
        }
        return (int)count;
    }

    private static bool BelongsToTableColumn(IElement column, IElement table) {
        IElement? current = column.ParentElement;
        while (current != null && !string.Equals(current.TagName, "table", StringComparison.OrdinalIgnoreCase)) current = current.ParentElement;
        return ReferenceEquals(current, table);
    }
}
