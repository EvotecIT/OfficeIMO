using System.Globalization;

namespace OfficeIMO.Reporting.Model;

internal sealed record ReportCrossTabCellStyle(double FontSize, ReportTextAlignment Alignment,
    bool Bold, ReportTextAppearance Appearance, string? NumberFormat = null) {
    internal CultureInfo? NumberCulture { get; init; }
}

internal sealed record ReportCrossTabLayout(double LabelWidth, double ColumnWidth, double HeaderHeight, double RowHeight,
    ReportCrossTabCellStyle RowLabel, ReportCrossTabCellStyle ColumnLabel, ReportCrossTabCellStyle Value,
    string TotalLabel, bool RepeatRowLabels, bool ShowRowTotals = true, bool ShowColumnTotals = true,
    bool AllowHorizontalContinuation = true, double CellPadding = 0);

internal readonly record struct ReportCrossTabColumns(int Start, int Count, bool IncludeRowLabel);

internal sealed record ReportCrossTabPageHeader(IReadOnlyList<ReportItem> Items, double Gap);

/// <summary>Produces a logical table and placed page fragments from the same evaluated cross-tab.</summary>
internal sealed class ReportCrossTabItem : ReportItem {
    private readonly ReportCrossTab _definition;
    private readonly ReportCrossTabLayout _layout;

    internal ReportCrossTabItem(ReportRectangle rectangle, string name, ReportCrossTab definition,
        ReportCrossTabLayout layout, ReportCrossTabPageHeader? followingPageHeader = null) : base(rectangle) {
        Name = name;
        _definition = definition;
        _layout = layout;
        FollowingPageHeader = followingPageHeader;
        if (!(rectangle.Left >= 0) || double.IsInfinity(rectangle.Left) || !IsDimension(layout.LabelWidth) || !IsDimension(layout.ColumnWidth)
            || !IsDimension(layout.HeaderHeight) || !IsDimension(layout.RowHeight)) {
            throw new ReportException("REPORT_CROSS_TAB_SIZE", name, "The cross-tab cell sizes must be positive and finite.");
        }
        double smallest = Math.Min(Math.Min(layout.LabelWidth, layout.ColumnWidth), Math.Min(layout.HeaderHeight, layout.RowHeight));
        if (!(layout.CellPadding >= 0 && 2 * layout.CellPadding < smallest)) {
            throw new ReportException("REPORT_CROSS_TAB_SIZE", name, "Cross-tab cell padding exceeds the bounds of its content.");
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

    internal IEnumerable<ReportCrossTabColumns> PageColumns(ReportCrossTabValues values, double width) {
        int remaining = ColumnCount(values);
        int start = 0;
        do {
            bool label = start == 0 || _layout.RepeatRowLabels;
            double usable = width - Rectangle.Left - (label ? _layout.LabelWidth : 0);
            int columns = (int)Math.Min(Math.Max(0, Math.Floor((usable + 0.001) / _layout.ColumnWidth)), remaining);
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
        var columns = new ReportCrossTabColumns(0, ColumnCount(values), IncludeRowLabel: true);
        scope.SpendWork((long)columns.Count + 1);
        var widths = new double[columns.Count + 1];
        widths[0] = _layout.LabelWidth;
        for (int i = 1; i < widths.Length; i++) widths[i] = _layout.ColumnWidth;
        for (int row = -1; row < RowCount(values); row++) {
            var band = MeasureRow(values, row, columns, scope, cancellationToken);
            var cells = band.Items.Select(item => (IReadOnlyList<ReportBand>)new[] {
                new ReportBand(band.Height, new[] { item with { Rectangle = item.Rectangle with { Left = 0 } } })
            }).ToArray();
            yield return new ReportBand(band.Height, Array.Empty<PlacedReportItem>()) {
                FlowRow = new ReportFlowTableRow(Name, widths, cells)
            };
        }
        if (FollowingPageHeader is { } after) {
            yield return ReportPaginator.MeasurePageBands(after.Items, scope, availableWidth, availableBandHeight, cancellationToken);
        }
    }

    internal ReportBand MeasureRow(ReportCrossTabValues values, int row, ReportCrossTabColumns columns,
        ReportScope scope, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        bool header = row < 0;
        double height = header ? _layout.HeaderHeight : _layout.RowHeight;
        scope.SpendWork((long)columns.Count + (columns.IncludeRowLabel ? 2 : 1));
        var items = new List<PlacedReportItem>(columns.Count + (columns.IncludeRowLabel ? 1 : 0));
        double left = Rectangle.Left;
        if (columns.IncludeRowLabel) {
            var style = header ? _layout.ColumnLabel with { Appearance = default } : _layout.RowLabel;
            Add(header ? null : row == values.Rows.Count ? _layout.TotalLabel : values.Rows[row].Value,
                style, _layout.LabelWidth);
        }

        int end = columns.Start + columns.Count;
        for (int column = columns.Start; column < end; column++) {
            token.ThrowIfCancellationRequested();
            object? value = header
                ? (column == values.Columns.Count ? _layout.TotalLabel : values.Columns[column].Value)
                : values.Value(row, column);
            Add(value, header ? _layout.ColumnLabel : _layout.Value, _layout.ColumnWidth);
        }
        return new ReportBand(height, items);

        void Add(object? value, ReportCrossTabCellStyle style, double width) {
            string text = value is IFormattable formattable && style.NumberFormat is not null
                ? formattable.ToString(style.NumberFormat, style.NumberCulture ?? scope.Culture)
                : Convert.ToString(value, scope.Culture) ?? string.Empty;
            scope.SpendWork(text.Length);
            var rectangle = new ReportRectangle(left, 0, width, height);
            items.Add(new PlacedReportText(rectangle, text, style.FontSize, style.Alignment, style.Bold,
                IsFieldHeading: header) {
                Appearance = style.Appearance,
                ScalarValue = value,
                ScalarFormat = style.NumberFormat,
                NumberCulture = style.NumberCulture,
                ContentPadding = _layout.CellPadding,
                ClipOverflow = style.NumberFormat is null
            });
            left += width;
        }
    }

    private int ColumnCount(ReportCrossTabValues values) => values.Columns.Count + (_layout.ShowRowTotals ? 1 : 0);
    private static bool IsDimension(double value) => value > 1 && !double.IsInfinity(value);
}
