using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private XElement WritePositionedChart(ReportCrossTabChartItem chart, PositionedBinding binding,
        double width, double headerHeight, double bodyCapacity) {
        const string location = "Crystal cross-tab companion chart";
        _token.ThrowIfCancellationRequested();
        var bounds = chart.Rectangle with { Top = chart.Rectangle.Top + headerHeight };
        if (!(bounds.Width > 0) || !(bounds.Height > 0) || chart.Rectangle.Top < 0
            || bounds.Left < 0 || bounds.Left + bounds.Width > width + .001
            || bounds.Top + bounds.Height > bodyCapacity + .001) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CHART_SIZE", location, "The chart exceeds the printable report body.");
        }

        var (field, group, sorting) = CrossTabAxis(binding, chart.CrossTab.ColumnField, chart.CrossTab.ColumnGrouping);
        return WriteChart(chart, bounds, location, chart.CrossTab.Dataset, ChartFieldLabel(field), group, sorting,
            ChartPointValues(CrossTabSum(binding, chart.CrossTab)));
    }

    private XElement WriteGroupedChart(ReportGroupedChartItem chart, ReportRectangle bounds, PositionedBinding binding) {
        const string location = "Crystal grouped chart";
        if (chart.Dataset != binding.Dataset.Name || chart.Group != binding.Dataset.Execution?.Group || binding.GroupName is null
            || chart.Summary is not { InGroup: true, AsPercentageOfReport: false, Calculation: null }
            || binding.Dataset.FieldTypes?.TryGetValue(chart.Summary.Field, out Type? valueType) != true) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CHART", location,
                "The chart requires its matching report grouping and an absolute typed summary.");
        }

        string chartScope = AnonymousName("ChartGroup");
        var (group, sorting) = WriteGroupAndSorts(chart.Group, chartScope, binding);
        var (label, value) = chart.ChartType switch {
            OfficeChartType.ColumnClustered when !chart.Group.IsCalendarMonth && chart.Summary.Operation == ReportSummaryOperation.Sum
                && valueType == typeof(decimal) => (
                    GroupCategoryLabel(),
                    PositionedCurrencySum(binding, chart.Summary.Field)),
            OfficeChartType.Line or OfficeChartType.Funnel or OfficeChartType.Pie or OfficeChartType.Doughnut
                when chart.Group.IsCalendarMonth == (chart.ChartType == OfficeChartType.Line)
                && chart.Summary.Operation == ReportSummaryOperation.Count && valueType == typeof(int) => (
                    chart.Group.IsCalendarMonth ? MonthChartLabel() : GroupCategoryLabel(),
                    "=" + PositionedRecordAggregate(new ReportExpressionDefinition.RecordAggregate(ReportSummaryOperation.Count,
                        new ReportExpressionDefinition.Field(chart.Summary.Field), InGroup: true, IsCalculated: false),
                        binding with { GroupName = chartScope }, PositionedScope.Group, location)),
            OfficeChartType.Area when chart.Group.IsCalendarMonth && chart.Summary.Operation == ReportSummaryOperation.Sum
                && valueType == typeof(double) => (
                    MonthChartLabel(),
                    "=" + PositionedSum(new ReportExpressionDefinition.Sum(chart.Summary.Field, InGroup: true),
                        binding with { GroupName = chartScope }, PositionedScope.Group)),
            _ => throw new ReportException("RDL_EXPORT_CRYSTAL_CHART", location,
                "The chart series, summary and grouping have no qualified editable representation.")
        };
        return WriteChart(chart, bounds, location, chart.Dataset, label, group, sorting, ChartPointValues(value));

        string GroupCategoryLabel() => chart.Group switch {
            { NumericKey: not null } => "=" + PositionedNumericGroupLabel(chart.Group, binding, "ChrW(160)"),
            { NamedCurrency: not null } => "=" + PositionedGroupLabel(chart.Group, binding),
            _ => ChartFieldLabel(FieldValue(binding, chart.Group.Field))
        };

        string MonthChartLabel() {
            string field = FieldValue(binding, chart.Group.Field);
            // ReportViewer substitutes a category ordinal when the label is empty.
            return $"=If(IsNothing({field}), ChrW(160), CDate({field}).ToString(\"yyyy-MM\", System.Globalization.CultureInfo.InvariantCulture))";
        }
    }

    private XElement WriteNumericChart(ReportNumericChartItem chart, ReportRectangle bounds, PositionedBinding binding) {
        var grid = chart.Grid;
        bool bubble = chart.ChartType == OfficeChartType.Bubble;
        if (grid.Dataset != binding.Dataset.Name || grid.Group.NumericKey is null || grid.Summaries.Count != (bubble ? 3 : 2)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CHART", chart.Title, "The chart requires its matching numeric detail value grid.");
        }

        string scope = AnonymousName("ChartGroup");
        var (group, sorting) = WriteGroupAndSorts(grid.Group, scope, binding);
        var groupBinding = binding with { GroupName = scope };
        _positionedCalculatedSumOrder |= binding.Dataset.Execution is { } execution && (execution.HasGroups || execution.Sorts.Count > 0);
        string x = Sum(grid.Summaries[0]);
        string y = Sum(grid.Summaries[1]);
        string? size = bubble ? Sum(grid.Summaries[2]) : null;
        string valid = $"Not IsNothing({x}) AndAlso Not IsNothing({y})";
        if (size is not null) valid += $" AndAlso CDbl({size}) > 0R";
        if (valid.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", chart.Title, "The chart grid filter exceeds the RDL expression limit.");
        }
        group.Add(new XElement(_ns + "Filters", new XElement(_ns + "Filter",
            new XElement(_ns + "FilterExpression", "=" + valid), new XElement(_ns + "Operator", "Equal"),
            new XElement(_ns + "FilterValues", new XElement(_ns + "FilterValue", new XAttribute("DataType", "Boolean"), "true")))));
        string label = "=" + PositionedNumericGroupLabel(grid.Group, binding, "ChrW(160)");
        return WriteChart(chart, bounds, chart.Title, grid.Dataset, label, group, sorting,
            ChartPointValues("=" + y, "=" + x, size is null ? null : "=" + size));

        string Sum(ReportRecordSummary summary) {
            var operand = summary.Calculation is null ? new ReportExpressionDefinition.Field(summary.Field)
                : summary.Calculation.Definition ?? throw new ReportException("RDL_EXPORT_CRYSTAL_CHART", summary.Field,
                    "The calculated chart measure has no qualified RDL translation.");
            return PositionedRecordAggregate(new ReportExpressionDefinition.RecordAggregate(ReportSummaryOperation.Sum,
                operand, InGroup: true, IsCalculated: summary.Calculation is not null), groupBinding, PositionedScope.Group, chart.Title);
        }
    }

    private XElement ChartPointValues(string y, string? x = null, string? size = null) =>
        new(_ns + "ChartDataPointValues", x is null ? null : new XElement(_ns + "X", x),
            new XElement(_ns + "Y", y), size is null ? null : new XElement(_ns + "Size", size));

    private static string ChartFieldLabel(string field) => $"=If(IsNothing({field}), {VbString(string.Empty)}, CStr({field}))";

    private XElement WriteChart(ReportSeriesChartItem chart, ReportRectangle bounds, string location, string dataset,
        string label, XElement group, XElement sorting, XElement values) {
        var grouped = chart as ReportGroupedChartItem;
        bool numeric = chart is ReportNumericChartItem;
        bool shape = grouped?.IsShape == true;
        bool bubble = chart.ChartType == OfficeChartType.Bubble;
        var category = new XElement(_ns + "ChartMember", group, sorting,
            new XElement(_ns + "Label", label));
        var series = new XElement(_ns + "ChartMember", Caption("Label", chart.SeriesName));
        var point = new XElement(_ns + "ChartDataPoint", values,
            numeric ? new XElement(_ns + "ChartMarker", new XElement(_ns + "Type", "Circle"),
                bubble ? null : Size("Size", 4, location, positive: true))
            : grouped?.SquareMarkerSize is double markerSize ? new XElement(_ns + "ChartMarker",
                new XElement(_ns + "Type", "Square"), Size("Size", markerSize, location, positive: true)) : null);
        var data = new XElement(_ns + "ChartData", new XElement(_ns + "ChartSeriesCollection",
            new XElement(_ns + "ChartSeries", new XAttribute("Name", AnonymousName("Series")),
                new XElement(_ns + "ChartDataPoints", point),
                new XElement(_ns + "Type", shape ? "Shape" : bubble ? "Scatter" : chart.ChartType.ToString()),
                shape || bubble ? new XElement(_ns + "Subtype", chart.ChartType.ToString()) : null)));
        var plot = new XElement(_ns + "ChartArea", new XAttribute("Name", AnonymousName("Plot")),
            shape ? null : Axis("ChartCategoryAxes", "Category", chart.CategoryTitle),
            shape ? null : Axis("ChartValueAxes", "Value", chart.ValueTitle),
            grouped is null || shape ? null : Background(ReportGroupedChartItem.PlotRgb));

        string appearance = chart.ChartType switch {
            OfficeChartType.Funnel =>
                "The editable RDL funnel keeps the stage values and order. The destination renderer supplies segment geometry, colors, and labels.",
            OfficeChartType.Pie or OfficeChartType.Doughnut =>
                "The editable RDL chart keeps the category values and order. The destination renderer supplies slice geometry, colors, and legend layout.",
            _ => "The editable RDL chart uses the destination renderer's axes, colors, labels and empty-data presentation. " +
                "The renderer can round values when plotting."
        };
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_CHART_APPEARANCE", OfficeDiagnosticSeverity.Warning,
            appearance, location, lossKind: OfficeConversionLossKind.Approximation));
        return new XElement(_ns + "Chart", new XAttribute("Name", AnonymousName("Chart")),
            Hierarchy("ChartCategoryHierarchy", category), Hierarchy("ChartSeriesHierarchy", series), data,
            new XElement(_ns + "ChartAreas", plot),
            grouped?.ShowLegend == true ? new XElement(_ns + "ChartLegends",
                new XElement(_ns + "ChartLegend", new XAttribute("Name", AnonymousName("Legend")),
                    new XElement(_ns + "Position", "RightCenter"), Font())) : null,
            new XElement(_ns + "ChartTitles", Title("ChartTitle", chart.Title)),
            Title("ChartNoDataMessage", string.Empty), WriteRectangle(bounds, location),
            new XElement(_ns + "DataSetName", dataset),
            Palette(),
            grouped?.BorderRgb is int border
                ? new XElement(_ns + "Style", Border("Border", ReportLineStyle.Single, 1, Color(border))) : null);

        IEnumerable<XElement> Palette() {
            if (!numeric && (grouped is null || shape)) yield break;
            yield return new XElement(_ns + "Palette", "Custom");
            yield return new XElement(_ns + "ChartCustomPaletteColors", new XElement(_ns + "ChartCustomPaletteColor",
                Color(numeric ? ReportNumericChartItem.SeriesRgb : ReportGroupedChartItem.ColumnRgb)));
        }

        XElement Hierarchy(string element, XElement member) =>
            new(_ns + element, new XElement(_ns + "ChartMembers", member));

        XElement Axis(string element, string name, string title) =>
            new(_ns + element, new XElement(_ns + "ChartAxis", new XAttribute("Name", name),
                new XElement(_ns + "ChartAxisTitle", Caption("Caption", title), Font()), Font(),
                grouped is null ? null : new XElement(_ns + "ChartMajorGridLines", new XElement(_ns + "Enabled", name == "Value" ? "True" : "False"))));

        XElement Title(string element, string title) =>
            new(_ns + element, new XAttribute("Name", AnonymousName("ChartTitle")),
                Caption("Caption", title), Font());

        XElement Font() => new(_ns + "Style", Caption("FontFamily", chart.FontFamily));

        XElement Background(int rgb) => new(_ns + "Style", new XElement(_ns + "BackgroundColor", Color(rgb)));

        XElement Caption(string element, string value) {
            string expression = "=" + VbString(value);
            if (expression.Length > MaxPositionedExpressionLength) {
                throw new ReportException("RDL_EXPORT_LIMIT", location, "A chart caption exceeds the RDL expression limit.");
            }
            return new XElement(_ns + element, expression);
        }
    }
}
