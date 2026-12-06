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
        return WriteColumnChart(chart, bounds, location, chart.CrossTab.Dataset, ChartFieldLabel(field), group, sorting,
            CrossTabSum(binding, chart.CrossTab));
    }

    private XElement WriteGroupedChart(ReportGroupedChartItem chart, ReportRectangle bounds, PositionedBinding binding) {
        const string location = "Crystal grouped chart";
        if (chart.Dataset != binding.Dataset.Name || chart.Group != binding.Dataset.Execution?.Group || binding.GroupName is null
            || chart.Summary is not { InGroup: true, AsPercentageOfReport: false, Calculation: null }
            || binding.Dataset.FieldTypes?.TryGetValue(chart.Summary.Field, out Type? valueType) != true
            || valueType != typeof(decimal)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CHART", location,
                "The chart requires its matching report grouping and an absolute Currency summary.");
        }

        var (group, sorting) = WriteGroupAndSorts(chart.Group, AnonymousName("ChartGroup"), binding);
        string label = chart.Group.NamedCurrency is not null ? "=" + PositionedGroupLabel(chart.Group, binding)
            : ChartFieldLabel(FieldValue(binding, chart.Group.Field));
        return WriteColumnChart(chart, bounds, location, chart.Dataset, label, group, sorting,
            PositionedCurrencySum(binding, chart.Summary.Field));
    }

    private static string ChartFieldLabel(string field) => $"=If(IsNothing({field}), {VbString(string.Empty)}, CStr({field}))";

    private XElement WriteColumnChart(ReportColumnChartItem chart, ReportRectangle bounds, string location, string dataset,
        string label, XElement group, XElement sorting, string value) {
        var grouped = chart as ReportGroupedChartItem;
        var category = new XElement(_ns + "ChartMember", group, sorting,
            new XElement(_ns + "Label", label));
        var series = new XElement(_ns + "ChartMember", Caption("Label", chart.ValueTitle));
        var point = new XElement(_ns + "ChartDataPoint", new XElement(_ns + "ChartDataPointValues",
            new XElement(_ns + "Y", value)));
        var data = new XElement(_ns + "ChartData", new XElement(_ns + "ChartSeriesCollection",
            new XElement(_ns + "ChartSeries", new XAttribute("Name", AnonymousName("Series")),
                new XElement(_ns + "ChartDataPoints", point), new XElement(_ns + "Type", "Column"))));
        var plot = new XElement(_ns + "ChartArea", new XAttribute("Name", AnonymousName("Plot")),
            Axis("ChartCategoryAxes", "Category", chart.CategoryTitle),
            Axis("ChartValueAxes", "Value", chart.ValueTitle),
            grouped is null ? null : Background(ReportGroupedChartItem.PlotRgb));

        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_CHART_APPEARANCE", OfficeDiagnosticSeverity.Warning,
            "The editable RDL column chart uses the destination renderer's axes, colors, labels and empty-data presentation. " +
            "The renderer can round values when plotting.",
            location, lossKind: OfficeConversionLossKind.Approximation));
        return new XElement(_ns + "Chart", new XAttribute("Name", AnonymousName("Chart")),
            Hierarchy("ChartCategoryHierarchy", category), Hierarchy("ChartSeriesHierarchy", series), data,
            new XElement(_ns + "ChartAreas", plot),
            new XElement(_ns + "ChartTitles", Title("ChartTitle", chart.Title)),
            Title("ChartNoDataMessage", string.Empty), WriteRectangle(bounds, location),
            new XElement(_ns + "DataSetName", dataset),
            grouped is null ? null : new XElement(_ns + "Palette", "Custom"),
            grouped is null ? null : new XElement(_ns + "ChartCustomPaletteColors",
                new XElement(_ns + "ChartCustomPaletteColor", Color(ReportGroupedChartItem.ColumnRgb))),
            grouped is null ? null : new XElement(_ns + "Style", Border("Border", ReportLineStyle.Single, 1, Color(grouped.BorderRgb))));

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
