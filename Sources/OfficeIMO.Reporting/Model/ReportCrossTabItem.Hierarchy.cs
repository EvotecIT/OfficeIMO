namespace OfficeIMO.Reporting.Model;

internal sealed record ReportCrossTabMeasureLayout(string Caption, ReportCrossTabCellStyle Label, ReportCrossTabCellStyle Value) {
    internal int? NumericDisplayPrecision { get; init; }
}

/// <summary>Geometry for two nested headings and measures printed one under another within a cell.</summary>
internal sealed record ReportCrossTabHierarchyLayout(double ParentRowWidth, double DetailRowWidth, double ParentHeaderHeight,
    IReadOnlyList<ReportCrossTabMeasureLayout> Measures);

internal sealed partial class ReportCrossTabItem {
    private void ValidateHierarchy(ReportCrossTabHierarchyLayout hierarchy) {
        double measureLabelWidth = MeasureLabelWidth(hierarchy);
        double detailHeaderHeight = HeaderHeight - hierarchy.ParentHeaderHeight;
        if (_definition.RowAxes.Count != 2 || _definition.ColumnAxes.Count != 2 || _definition.Measures.Count != 2
            || hierarchy.Measures.Count != _definition.Measures.Count || !_layout.ShowRowTotals || !_layout.ShowColumnTotals
            || !_layout.RowTotalsFirst || !_layout.ColumnTotalsFirst
            || !(hierarchy.ParentRowWidth > 2 * _layout.CellPadding && hierarchy.DetailRowWidth > 2 * _layout.CellPadding
                && measureLabelWidth > 2 * _layout.CellPadding && hierarchy.ParentHeaderHeight > 2 * _layout.CellPadding
                && detailHeaderHeight > 2 * _layout.CellPadding)) {
            throw new ReportException("REPORT_CROSS_TAB_HIERARCHY", Name,
                "The grouped grid requires two levels and two measures with printable leading totals, headings and measure labels.");
        }
    }

    internal ReportBand MeasureHierarchyPage(ReportCrossTabValues values, ReportCrossTabHierarchyLayout hierarchy,
        ReportCrossTabColumns columns, int rowStart, int rowCount, ReportScope scope, CancellationToken token) {
        // The layout with blank trailing sections requires intact group captions.
        // Coordinates include a leading grand total, so the first member at a
        // continuation boundary must be a child of the axis root.
        bool intact = FollowingPageHeader?.TrailingSpace is not null;
        if (intact && (rowStart > 0 && !ReferenceEquals(values.Rows[rowStart - 1].Parent, values.RowRoot)
            || columns.Start > 0 && !ReferenceEquals(values.Columns[columns.Start - 1].Parent, values.ColumnRoot))) {
            throw new ReportException("REPORT_CROSS_TAB_SPLIT_GROUP", Name,
                "The page break would divide a merged cross-tab heading.");
        }
        scope.SpendWork((long)columns.Count + 1);
        var items = new List<PlacedReportItem>();
        var rules = new List<PlacedReportRule>();
        var uniqueRules = new HashSet<PlacedReportRule>();
        var offsets = new double[columns.Count + 1];
        offsets[0] = Rectangle.Left + (columns.IncludeRowLabel ? _layout.LabelWidth : 0);
        for (int c = 0; c < columns.Count; c++) {
            offsets[c + 1] = offsets[c] + ColumnWidthAt(columns.Start + c, values.Columns.Count);
        }
        MeasureHeadings();
        if (columns.IncludeRowLabel) MeasureRowHeadings();
        for (int row = 0; row < rowCount; row++) {
            token.ThrowIfCancellationRequested();
            int dataRow = DataIndex(rowStart + row, values.Rows.Count, totalsFirst: true);
            double top = HeaderHeight + row * RowHeight;
            if (columns.IncludeRowLabel) {
                double labelLeft = Rectangle.Left + hierarchy.ParentRowWidth + hierarchy.DetailRowWidth;
                var label = new ReportRectangle(labelLeft, top, MeasureLabelWidth(hierarchy), RowHeight);
                AddStack(label, hierarchy.Measures[0].Caption, hierarchy.Measures[1].Caption, labels: true);
            }
            for (int c = 0; c < columns.Count; c++) {
                token.ThrowIfCancellationRequested();
                int dataColumn = DataIndex(columns.Start + c, values.Columns.Count, totalsFirst: true);
                var bounds = new ReportRectangle(offsets[c], top, offsets[c + 1] - offsets[c], RowHeight);
                AddStack(bounds, values.Value(dataRow, dataColumn), values.Value(dataRow, dataColumn, 1), labels: false);
            }
        }
        items.AddRange(rules);
        return new ReportBand(HeaderHeight + rowCount * RowHeight, items);

        void MeasureHeadings() {
            int c = 0;
            if (columns.Start == 0 && columns.Count != 0) {
                Add(_layout.TotalLabel, _layout.ColumnLabel, new ReportRectangle(offsets[0], 0, offsets[1] - offsets[0], HeaderHeight),
                    header: true);
                c++;
            }
            while (c < columns.Count) {
                token.ThrowIfCancellationRequested();
                var parent = Parent(values.Columns[columns.Start + c - 1], values.ColumnRoot);
                int start = c;
                do {
                    var member = values.Columns[columns.Start + c - 1];
                    var bounds = new ReportRectangle(offsets[c], hierarchy.ParentHeaderHeight, offsets[c + 1] - offsets[c],
                        HeaderHeight - hierarchy.ParentHeaderHeight);
                    Add(ColumnDetailLabel(member, values.ColumnRoot, scope), _layout.ColumnLabel, bounds, header: true);
                    c++;
                } while (c < columns.Count && ReferenceEquals(parent, Parent(values.Columns[columns.Start + c - 1], values.ColumnRoot)));
                Add(parent.Value, _layout.ColumnLabel, new ReportRectangle(offsets[start], 0, offsets[c] - offsets[start],
                    hierarchy.ParentHeaderHeight), header: true);
            }
        }

        void MeasureRowHeadings() {
            int row = 0;
            double left = Rectangle.Left;
            if (rowStart == 0 && rowCount != 0) {
                Add(_layout.TotalLabel, _layout.RowLabel, new ReportRectangle(left, HeaderHeight,
                    hierarchy.ParentRowWidth + hierarchy.DetailRowWidth, RowHeight));
                row++;
            }
            while (row < rowCount) {
                token.ThrowIfCancellationRequested();
                var parent = Parent(values.Rows[rowStart + row - 1], values.RowRoot);
                int start = row;
                do {
                    token.ThrowIfCancellationRequested();
                    var member = values.Rows[rowStart + row - 1];
                    double top = HeaderHeight + row * RowHeight;
                    Add(ReferenceEquals(member, parent) ? _layout.TotalLabel : member.Value, _layout.RowLabel,
                        new ReportRectangle(left + hierarchy.ParentRowWidth, top, hierarchy.DetailRowWidth, RowHeight), wrap: true);
                    row++;
                } while (row < rowCount && ReferenceEquals(parent, Parent(values.Rows[rowStart + row - 1], values.RowRoot)));
                Add(parent.Value, _layout.RowLabel, new ReportRectangle(left, HeaderHeight + start * RowHeight,
                    hierarchy.ParentRowWidth, (row - start) * RowHeight), wrap: true);
            }
        }

        void AddStack(ReportRectangle bounds, object? first, object? second, bool labels) {
            var firstStyle = labels ? hierarchy.Measures[0].Label : hierarchy.Measures[0].Value;
            var secondStyle = labels ? hierarchy.Measures[1].Label : hierarchy.Measures[1].Value;
            var appearance = firstStyle.Appearance;
            if (appearance.BackgroundRgb is int fill) {
                scope.SpendWork(1);
                items.Add(new PlacedReportFilledBox(bounds, fill, 0));
            }
            if (appearance.Frame) {
                scope.SpendWork(4);
                AddRule(bounds with { Height = 0 });
                AddRule(bounds with { Top = bounds.Top + bounds.Height, Height = 0 });
                AddRule(bounds with { Width = 0 });
                AddRule(bounds with { Left = bounds.Left + bounds.Width, Width = 0 });
            }
            double padding = _layout.CellPadding;
            double lineHeight = (bounds.Height - 2 * padding) / 2;
            var inner = new ReportRectangle(bounds.Left + padding, bounds.Top + padding, bounds.Width - 2 * padding, lineHeight);
            Add(first, firstStyle with { Appearance = firstStyle.Appearance with { Frame = false, BackgroundRgb = null } },
                inner, inset: false, numericDisplayPrecision: labels ? null : hierarchy.Measures[0].NumericDisplayPrecision);
            Add(second, secondStyle with { Appearance = secondStyle.Appearance with { Frame = false, BackgroundRgb = null } },
                inner with { Top = inner.Top + lineHeight }, inset: false,
                numericDisplayPrecision: labels ? null : hierarchy.Measures[1].NumericDisplayPrecision);

            void AddRule(ReportRectangle rectangle) {
                var rule = new PlacedReportRule(rectangle, appearance.FrameWidth) { StrokeRgb = appearance.BorderRgb ?? 0 };
                if (uniqueRules.Add(rule)) rules.Add(rule);
            }
        }

        void Add(object? value, ReportCrossTabCellStyle style, ReportRectangle bounds, bool header = false, bool wrap = false, bool inset = true,
            int? numericDisplayPrecision = null) {
            scope.SpendWork(1);
            var item = CellText(value, style, bounds, scope, header, inset ? _layout.CellPadding : 0);
            if (intact) {
                RequireSingleLine(item);
                item = item with { ClipOverflow = false };
            } else if (wrap) {
                item = item with { ClipOverflow = false, TruncateWrappedLines = true, LineHeight = 1.1 * item.FontSize };
            }
            if (numericDisplayPrecision is not null) item = item with { NumericDisplayPrecision = numericDisplayPrecision };
            items.Add(item);
        }
    }

    private IEnumerable<ReportBand> MeasureHierarchyForFlow(ReportCrossTabValues values, ReportCrossTabHierarchyLayout hierarchy,
        ReportScope scope, CancellationToken token) {
        int columnCount = ColumnCount(values);
        scope.SpendWork((long)columnCount + 3);
        var widths = new double[columnCount + 3];
        widths[0] = hierarchy.ParentRowWidth;
        widths[1] = hierarchy.DetailRowWidth;
        widths[2] = MeasureLabelWidth(hierarchy);
        for (int c = 0; c < columnCount; c++) widths[c + 3] = ColumnWidthAt(c, values.Columns.Count);
        // Preserve the plain column paths for editable formats. For intact groups,
        // take spans from the parent nodes, including each leading subtotal. Labels
        // alone cannot distinguish null members or equal text under different parents.
        var groups = FollowingPageHeader?.TrailingSpace is null ? null : new List<ReportFlowColumnGroup>();
        var headings = new IReadOnlyList<ReportBand>[widths.Length];
        for (int c = 0; c < headings.Length; c++) {
            token.ThrowIfCancellationRequested();
            if (groups is not null && c >= 4) {
                var member = values.Columns[c - 4];
                if (ReferenceEquals(member.Parent, values.ColumnRoot)) {
                    var heading = Cell(member.Value, _layout.ColumnLabel, c, hierarchy.ParentHeaderHeight, header: true);
                    groups.Add(new ReportFlowColumnGroup(heading, member.ChildCount + 1));
                }
            }
            object? label = c switch {
                < 3 => null,
                3 => _layout.TotalLabel,
                _ => FlowColumnLabel(values.Columns[c - 4])
            };
            headings[c] = [Cell(label, _layout.ColumnLabel, c, HeaderHeight, header: true)];
        }
        yield return Row(headings, HeaderHeight, columns: groups);
        for (int row = 0; row < RowCount(values); row++) {
            token.ThrowIfCancellationRequested();
            int dataRow = DataIndex(row, values.Rows.Count, totalsFirst: true);
            var member = dataRow == values.Rows.Count ? null : values.Rows[dataRow];
            var parent = member is null ? null : Parent(member, values.RowRoot);
            var cells = new IReadOnlyList<ReportBand>[widths.Length];
            cells[0] = [Cell(member is null ? _layout.TotalLabel : parent!.Value, _layout.RowLabel, 0, RowHeight)];
            cells[1] = [Cell(member is null ? null : ReferenceEquals(member, parent) ? _layout.TotalLabel : member.Value,
                _layout.RowLabel, 1, RowHeight)];
            cells[2] = [Cell(hierarchy.Measures[0].Caption, hierarchy.Measures[0].Label, 2, RowHeight / 2),
                Cell(hierarchy.Measures[1].Caption, hierarchy.Measures[1].Label, 2, RowHeight / 2)];
            for (int c = 0; c < columnCount; c++) {
                token.ThrowIfCancellationRequested();
                int dataColumn = DataIndex(c, values.Columns.Count, totalsFirst: true);
                cells[c + 3] = [Cell(values.Value(dataRow, dataColumn), hierarchy.Measures[0].Value, c + 3, RowHeight / 2),
                    Cell(values.Value(dataRow, dataColumn, 1), hierarchy.Measures[1].Value, c + 3, RowHeight / 2)];
            }
            int span = member is null ? 1 : ReferenceEquals(member, parent) ? member.ChildCount + 1 : 0;
            yield return Row(cells, RowHeight, span);
        }

        object? FlowColumnLabel(ReportCrossTabMember member) {
            if (!ReferenceEquals(member.Parent, values.ColumnRoot)) return ColumnDetailLabel(member, values.ColumnRoot, scope);
            string year = Convert.ToString(member.Value, scope.Culture) ?? string.Empty;
            return year.Length == 0 ? _layout.TotalLabel : year + " " + _layout.TotalLabel;
        }

        ReportBand Cell(object? value, ReportCrossTabCellStyle style, int column, double height, bool header = false) {
            scope.SpendWork(1);
            return new ReportBand(height, [CellText(value, style, new ReportRectangle(0, 0, widths[column], height), scope, header, 0)]);
        }

        ReportBand Row(IReadOnlyList<IReadOnlyList<ReportBand>> cells, double height, int span = 0,
            IReadOnlyList<ReportFlowColumnGroup>? columns = null) =>
            new(height, Array.Empty<PlacedReportItem>()) {
                FlowRow = new ReportFlowTableRow(Name, widths, cells) { GroupRows = span, ColumnGroups = columns }
            };
    }

    private double MeasureLabelWidth(ReportCrossTabHierarchyLayout hierarchy) =>
        _layout.LabelWidth - hierarchy.ParentRowWidth - hierarchy.DetailRowWidth;

    private static ReportCrossTabMember Parent(ReportCrossTabMember member, ReportCrossTabMember root) =>
        ReferenceEquals(member.Parent, root) ? member : member.Parent!;

    private object? ColumnDetailLabel(ReportCrossTabMember member, ReportCrossTabMember root, ReportScope scope) =>
        ReferenceEquals(member.Parent, root) ? _layout.TotalLabel : member.Value is null ? null
            : _definition.ColumnAxes[1].Grouping == ReportCrossTabGrouping.CalendarQuarter
                ? string.Format(scope.Culture, "{0}/{1}", member.Value, member.Parent!.Value) : member.Value;
}
