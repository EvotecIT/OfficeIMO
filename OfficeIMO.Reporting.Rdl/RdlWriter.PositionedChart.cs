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

        var (field, group, sorting) = CrossTabAxis(binding, chart.CrossTab.ColumnField);
        var category = new XElement(_ns + "ChartMember", group, sorting,
            new XElement(_ns + "Label", $"=If(IsNothing({field}), {VbString(string.Empty)}, CStr({field}))"));
        var series = new XElement(_ns + "ChartMember", Caption("Label", chart.ValueTitle));
        var point = new XElement(_ns + "ChartDataPoint", new XElement(_ns + "ChartDataPointValues",
            new XElement(_ns + "Y", CrossTabSum(binding, chart.CrossTab))));
        var data = new XElement(_ns + "ChartData", new XElement(_ns + "ChartSeriesCollection",
            new XElement(_ns + "ChartSeries", new XAttribute("Name", AnonymousName("Series")),
                new XElement(_ns + "ChartDataPoints", point), new XElement(_ns + "Type", "Column"))));
        var plot = new XElement(_ns + "ChartArea", new XAttribute("Name", AnonymousName("Plot")),
            Axis("ChartCategoryAxes", "Category", chart.CategoryTitle),
            Axis("ChartValueAxes", "Value", chart.ValueTitle));

        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_CHART_APPEARANCE", OfficeDiagnosticSeverity.Warning,
            "The editable RDL column chart uses the destination renderer's axes, colors, labels and empty-data presentation. " +
            "The renderer can round values when plotting.",
            location, lossKind: OfficeConversionLossKind.Approximation));
        return new XElement(_ns + "Chart", new XAttribute("Name", AnonymousName("Chart")),
            Hierarchy("ChartCategoryHierarchy", category), Hierarchy("ChartSeriesHierarchy", series), data,
            new XElement(_ns + "ChartAreas", plot),
            new XElement(_ns + "ChartTitles", Title("ChartTitle", chart.Title)),
            Title("ChartNoDataMessage", string.Empty), WriteRectangle(bounds, location),
            new XElement(_ns + "DataSetName", chart.CrossTab.Dataset));

        XElement Hierarchy(string element, XElement member) =>
            new(_ns + element, new XElement(_ns + "ChartMembers", member));

        XElement Axis(string element, string name, string title) =>
            new(_ns + element, new XElement(_ns + "ChartAxis", new XAttribute("Name", name),
                new XElement(_ns + "ChartAxisTitle", Caption("Caption", title), Font()), Font()));

        XElement Title(string element, string title) =>
            new(_ns + element, new XAttribute("Name", AnonymousName("ChartTitle")),
                Caption("Caption", title), Font());

        XElement Font() => new(_ns + "Style", Caption("FontFamily", chart.FontFamily));

        XElement Caption(string element, string value) {
            string expression = "=" + VbString(value);
            if (expression.Length > MaxPositionedExpressionLength) {
                throw new ReportException("RDL_EXPORT_LIMIT", location, "A chart caption exceeds the RDL expression limit.");
            }
            return new XElement(_ns + element, expression);
        }
    }
}
