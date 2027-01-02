using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

internal sealed record ReportCrossTabCellStyle(double FontSize, ReportTextAlignment Alignment,
    bool Bold, ReportTextAppearance Appearance, string? NumberFormat = null) {
    internal CultureInfo? NumberCulture { get; init; }
}

internal sealed record ReportCrossTabLayout(double LabelWidth, double ColumnWidth, double HeaderHeight, double RowHeight,
    ReportCrossTabCellStyle RowLabel, ReportCrossTabCellStyle ColumnLabel, ReportCrossTabCellStyle Value,
    string TotalLabel, bool RepeatRowLabels, bool ShowRowTotals = true, bool ShowColumnTotals = true,
    bool AllowHorizontalContinuation = true, double CellPadding = 0) {
    internal bool RowTotalsFirst { get; init; }
    internal bool ColumnTotalsFirst { get; init; }
    internal double? RowTotalWidth { get; init; }
    internal ReportCrossTabHierarchyLayout? Hierarchy { get; init; }
    internal IReadOnlyDictionary<(bool AllRows, bool AllColumns), ReportExpression>? Displays { get; init; }
}

internal readonly record struct ReportCrossTabColumns(int Start, int Count, bool IncludeRowLabel);

internal sealed record ReportCrossTabBlankBands(double DetailHeight, double FooterHeight);

internal sealed record ReportCrossTabPageHeader(IReadOnlyList<ReportItem> Items, double Gap) {
    internal ReportCrossTabBlankBands? TrailingSpace { get; init; }
}

/// <summary>Produces a logical table and placed page fragments from the same evaluated cross-tab.</summary>
internal sealed partial class ReportCrossTabItem : ReportItem {
    private static readonly char[] HeadingBreaks = ['\r', '\n', '\t', '\u0085', '\u2028', '\u2029'];
    private readonly ReportCrossTab _definition;
    private readonly ReportCrossTabLayout _layout;

    internal ReportCrossTabItem(ReportRectangle rectangle, string name, ReportCrossTab definition,
        ReportCrossTabLayout layout, ReportCrossTabPageHeader? followingPageHeader = null) : base(rectangle) {
        Name = name;
        _definition = definition;
        _layout = layout;
        FollowingPageHeader = followingPageHeader;
        if (!(rectangle.Left >= 0) || double.IsInfinity(rectangle.Left) || !IsDimension(layout.LabelWidth) || !IsDimension(layout.ColumnWidth)
            || !IsDimension(layout.HeaderHeight) || !IsDimension(layout.RowHeight)
            || (layout.RowTotalWidth is double totalWidth && !IsDimension(totalWidth))) {
            throw new ReportException("REPORT_CROSS_TAB_SIZE", name, "The cross-tab cell sizes must be positive and finite.");
        }
        double smallest = Math.Min(Math.Min(layout.LabelWidth, layout.ColumnWidth), Math.Min(layout.HeaderHeight, layout.RowHeight));
        if (layout.RowTotalWidth is double width) smallest = Math.Min(smallest, width);
        if (!(layout.CellPadding >= 0 && 2 * layout.CellPadding < smallest)) {
            throw new ReportException("REPORT_CROSS_TAB_SIZE", name, "Cross-tab cell padding exceeds the bounds of its content.");
        }
        if (layout.Hierarchy is { } hierarchy) ValidateHierarchy(hierarchy);
        else if (!definition.IsSimpleSum) {
            throw new ReportException("REPORT_CROSS_TAB_HIERARCHY", name, "Grouped matrix values require a grouped layout.");
        }
    }

    internal string Name { get; }
    internal ReportCrossTab Definition => _definition;
    internal ReportCrossTabLayout Layout => _layout;
    internal ReportCrossTabPageHeader? FollowingPageHeader { get; }
    internal double HeaderHeight => _layout.HeaderHeight;
    internal double RowHeight => _layout.RowHeight;
    internal int RowCount(ReportCrossTabValues values) => values.Rows.Count + (_layout.ShowColumnTotals ? 1 : 0);

    internal ReportCrossTabValues Evaluate(ReportScope scope, CancellationToken token) => scope.CrossTab(_definition, token);

    internal IEnumerable<ReportCrossTabColumns> PageColumns(ReportCrossTabValues values, double width, CancellationToken token) {
        int remaining = ColumnCount(values);
        int start = 0;
        do {
            bool label = start == 0 || _layout.RepeatRowLabels;
            double usable = width - Rectangle.Left - (label ? _layout.LabelWidth : 0);
            double widthBudget = usable + 0.001;
            int columns = 0;
            while (columns < remaining) {
                token.ThrowIfCancellationRequested();
                double columnWidth = ColumnWidthAt(start + columns, values.Columns.Count);
                if (columnWidth > widthBudget) break;
                widthBudget -= columnWidth;
                columns++;
            }
            if (columns != remaining && !_layout.AllowHorizontalContinuation) {
                throw new ReportException("REPORT_CROSS_TAB_HORIZONTAL", Name,
                    "The authored cross-tab requires horizontal continuation outside this layout profile.");
            }
            if (usable < -0.001 || (columns == 0 && remaining != 0)) {
                throw new ReportException("REPORT_WIDTH_OVERFLOW", Name, "A cross-tab column exceeds the printable width.");
            }
            yield return new ReportCrossTabColumns(start, columns, label);
            start += columns;
            remaining -= columns;
        } while (remaining > 0);
    }

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        // The flow view keeps a single logical table. The paginator owns page-size fragments.
        var values = Evaluate(scope, cancellationToken);
        if (_layout.Hierarchy is { } hierarchy) {
            foreach (var band in MeasureHierarchyForFlow(values, hierarchy, scope, cancellationToken)) yield return band;
        } else {
            foreach (var band in MeasureTableForFlow(values, scope, cancellationToken)) yield return band;
        }
        if (FollowingPageHeader is { } after) {
            yield return ReportPaginator.MeasurePageBands(after.Items, scope, availableWidth, availableBandHeight, cancellationToken);
        }
    }

    private IEnumerable<ReportBand> MeasureTableForFlow(ReportCrossTabValues values, ReportScope scope, CancellationToken cancellationToken) {
        var columns = new ReportCrossTabColumns(0, ColumnCount(values), IncludeRowLabel: true);
        scope.SpendWork((long)columns.Count + 1);
        var widths = new double[columns.Count + 1];
        widths[0] = _layout.LabelWidth;
        for (int i = 1; i < widths.Length; i++) widths[i] = ColumnWidthAt(i - 1, values.Columns.Count);
        for (int row = -1; row < RowCount(values); row++) {
            var band = MeasureRow(values, row, columns, scope, cancellationToken, forFlow: true);
            var cells = band.Items.Select(item => (IReadOnlyList<ReportBand>)new[] {
                new ReportBand(band.Height, new[] { item with { Rectangle = item.Rectangle with { Left = 0 } } })
            }).ToArray();
            yield return new ReportBand(band.Height, Array.Empty<PlacedReportItem>()) {
                FlowRow = new ReportFlowTableRow(Name, widths, cells)
            };
        }
    }

    internal ReportBand MeasureRow(ReportCrossTabValues values, int row, ReportCrossTabColumns columns,
        ReportScope scope, CancellationToken token, bool forFlow = false) {
        token.ThrowIfCancellationRequested();
        bool header = row < 0;
        int dataRow = header ? -1 : DataIndex(row, values.Rows.Count, _layout.ShowColumnTotals && _layout.ColumnTotalsFirst);
        double height = header ? _layout.HeaderHeight : _layout.RowHeight;
        scope.SpendWork((long)columns.Count + (columns.IncludeRowLabel ? 2 : 1));
        var items = new List<PlacedReportItem>(columns.Count + (columns.IncludeRowLabel ? 1 : 0));
        double left = Rectangle.Left;
        if (columns.IncludeRowLabel) {
            var style = header ? _layout.ColumnLabel with { Appearance = default } : _layout.RowLabel;
            Add(header ? null : dataRow == values.Rows.Count ? _layout.TotalLabel : values.Rows[dataRow].Value,
                style, _layout.LabelWidth);
        }

        int end = columns.Start + columns.Count;
        for (int column = columns.Start; column < end; column++) {
            token.ThrowIfCancellationRequested();
            int dataColumn = DataIndex(column, values.Columns.Count, _layout.ShowRowTotals && _layout.RowTotalsFirst);
            object? value = header
                ? (dataColumn == values.Columns.Count ? _layout.TotalLabel : values.Columns[dataColumn].Value)
                : values.Value(dataRow, dataColumn);
            string? caption = null;
            if (!header && _layout.Displays is { } displays &&
                displays.TryGetValue((dataRow == values.Rows.Count, dataColumn == values.Columns.Count), out var display)) {
                var cellScope = scope.WithCurrentFieldValue(value, new ReportCrossTabCell(values, _layout, row, column));
                caption = (string?)display.Evaluate(cellScope, token) ?? string.Empty;
            }
            Add(value, header ? _layout.ColumnLabel : _layout.Value, ColumnWidthAt(column, values.Columns.Count), caption);
        }
        return new ReportBand(height, items);

        void Add(object? value, ReportCrossTabCellStyle style, double width, string? caption = null) {
            var rectangle = new ReportRectangle(left, 0, width, height);
            var cell = CellText(value, style, rectangle, scope, header, _layout.CellPadding);
            if (caption is not null) {
                scope.SpendWork(caption.Length);
                cell = cell with { Value = caption, HasDisplayOverride = true };
            }
            // Cutting even one digit can make distinct keys indistinguishable, and a display formula
            // must print in full. A text label is clipped to its fixed cell and stays whole in a flow table.
            bool number = value is int && style.NumberFormat is null;
            if (caption is not null || number || forFlow && value is string && style.NumberFormat is null) {
                if (!forFlow) RequireSingleLine(cell, checkHeight: caption is not null);
                cell = cell with { ClipOverflow = false };
            }
            items.Add(cell);
            left += width;
        }
    }

    private void RequireSingleLine(PlacedReportText cell, bool checkHeight = true) {
        var fontStyle = cell.Bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular;
        double padding = 2 * cell.ContentPadding;
        if (cell.Value.Length != 0 && (cell.Value.IndexOfAny(HeadingBreaks) >= 0
            || checkHeight && cell.FontSize > cell.Rectangle.Height - padding
            || ReportStandardTextMetrics.PortableWidth1000(cell.Value, cell.FontSize, fontStyle)
                * cell.FontSize / 1000 > cell.Rectangle.Width - padding - .05)) {
            throw new ReportException("REPORT_CROSS_TAB_KEY_WIDTH", Name,
                "A cross-tab label cannot fit on one line in its fixed cell.");
        }
    }

    private static PlacedReportText CellText(object? value, ReportCrossTabCellStyle style,
        ReportRectangle bounds, ReportScope scope, bool header, double padding) {
        string text = value is IFormattable formattable && style.NumberFormat is not null
            ? formattable.ToString(style.NumberFormat, style.NumberCulture ?? scope.Culture)
            : Convert.ToString(value, scope.Culture) ?? string.Empty;
        scope.SpendWork(text.Length);
        return new PlacedReportText(bounds, text, style.FontSize, style.Alignment, style.Bold, IsFieldHeading: header) {
            Appearance = style.Appearance,
            ScalarValue = value,
            ScalarFormat = style.NumberFormat,
            NumberCulture = style.NumberCulture,
            ContentPadding = padding,
            ClipOverflow = style.NumberFormat is null
        };
    }

    private int ColumnCount(ReportCrossTabValues values) => values.Columns.Count + (_layout.ShowRowTotals ? 1 : 0);
    private double ColumnWidthAt(int position, int columnCount) =>
        _layout.ShowRowTotals && DataIndex(position, columnCount, _layout.RowTotalsFirst) == columnCount
            ? _layout.RowTotalWidth ?? _layout.ColumnWidth
            : _layout.ColumnWidth;

    internal static int DataIndex(int position, int detailCount, bool totalsFirst) =>
        totalsFirst ? position == 0 ? detailCount : position - 1 : position;

    private static bool IsDimension(double value) => value > 1 && !double.IsInfinity(value);
}
