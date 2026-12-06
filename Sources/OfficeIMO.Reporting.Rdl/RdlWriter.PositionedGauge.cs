using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private (IReadOnlyList<XElement> Items, double Height) WriteGroupedGauges(
        IEnumerable<ReportItem> prologue, PositionedBinding binding, double top, double bodyCapacity) {
        var items = new List<XElement>();
        double start = top;
        foreach (var gauge in prologue.OfType<ReportPositionedBandItem>()
            .SelectMany(band => band.Items.OfType<ReportGroupedGaugeItem>())) {
            _token.ThrowIfCancellationRequested();
            const double titleHeight = 17D;
            double rowHeight = Math.Min(Math.Min(90D, bodyCapacity - titleHeight), Math.Max(46D, gauge.Rectangle.Height));
            if (rowHeight < 46) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_CHART_SIZE", gauge.Title,
                    "The editable gauge needs room for its title and first group in the printable body.");
            }
            var rectangle = new ReportRectangle(gauge.Rectangle.Left, top, gauge.Rectangle.Width, titleHeight + rowHeight);
            items.Add(WriteGroupedGauge(gauge, binding, rectangle, titleHeight, rowHeight));
            top = rectangle.Top + rectangle.Height;
        }
        return (items, top - start);
    }

    private XElement WriteGroupedGauge(ReportGroupedGaugeItem gauge, PositionedBinding binding, ReportRectangle rectangle,
        double titleHeight, double rowHeight) {
        string location = gauge.Title;
        if (gauge.Dataset != binding.Dataset.Name || gauge.Group != binding.Dataset.Execution?.Group || binding.GroupName is null
            || gauge.Group is { IsCalendarMonth: true } or { NamedCurrency: not null }
            || gauge.Count is not { InGroup: true, AsPercentageOfReport: false, Operation: ReportSummaryOperation.Count, Calculation: null }
            || gauge.Target is not { InGroup: true, AsPercentageOfReport: false, Operation: ReportSummaryOperation.Average }) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CHART", location, "The gauge requires its matching text group, count and average target.");
        }
        string groupName = AnonymousName("GaugeGroup");
        var (group, sorting) = WriteGroupAndSorts(gauge.Group, groupName, binding);
        var groupBinding = binding with { GroupName = groupName };
        var countSummary = new ReportExpressionDefinition.RecordAggregate(ReportSummaryOperation.Count,
            new ReportExpressionDefinition.Field(gauge.Count.Field), InGroup: true, IsCalculated: false);
        var targetSummary = new ReportExpressionDefinition.RecordAggregate(ReportSummaryOperation.Average,
            gauge.Target.Calculation?.Definition ?? new ReportExpressionDefinition.Field(gauge.Target.Field),
            InGroup: true, IsCalculated: gauge.Target.Calculation is not null);
        string count = PositionedRecordAggregate(countSummary, groupBinding, PositionedScope.Group, location);
        string target = PositionedRecordAggregate(targetSummary, groupBinding, PositionedScope.Group, location);
        string targetInput = PositionedAggregateInput(targetSummary, binding, location);
        string datasetName = VbString(binding.Dataset.Name);
        // All group averages lie within the input range, and all group counts are bounded by the dataset row count.
        string minimum = $"=System.Math.Min(0.0, CDbl(Min({targetInput}, {datasetName})))";
        string maximum = $"=System.Math.Max(1.0, System.Math.Max(CDbl(Max({targetInput}, {datasetName})), CDbl(CountRows({datasetName}))))";
        string category = $"First({FieldValue(binding, gauge.Group.Field)}, {VbString(groupName)})";
        var panel = WriteRadialGaugePanel(gauge.FontFamily, count, target, category, minimum, maximum, location);
        var caption = GaugeTitle(gauge, rectangle.Width, titleHeight);
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_GAUGE_LAYOUT", OfficeDiagnosticSeverity.Warning,
            "The editable RDL lays out one gauge per group below the report header. It preserves both measures and uses a shared scale bounded by the dataset inputs. " +
            "The gauge grid, scale, and pagination can differ from Crystal.",
            location, lossKind: OfficeConversionLossKind.Approximation));
        var columns = new XElement(_ns + "TablixColumns",
            new XElement(_ns + "TablixColumn", Size("Width", rectangle.Width, location, positive: true)));
        return new XElement(_ns + "Tablix", new XAttribute("Name", AnonymousName("GaugeList")),
            new XElement(_ns + "TablixBody", columns, new XElement(_ns + "TablixRows", Row(titleHeight, caption), Row(rowHeight, panel))),
            Hierarchy("TablixColumnHierarchy", [new XElement(_ns + "TablixMember")]),
            Hierarchy("TablixRowHierarchy", [new XElement(_ns + "TablixMember", new XElement(_ns + "KeepWithGroup", "After")),
                new XElement(_ns + "TablixMember", group, sorting)]),
            new XElement(_ns + "DataSetName", binding.Dataset.Name),
            new XElement(_ns + "NoRowsMessage", "=" + VbString(location)), WriteRectangle(rectangle, location));

        XElement Row(double height, XElement item) => new(_ns + "TablixRow", Size("Height", height, location, positive: true),
            new XElement(_ns + "TablixCells", new XElement(_ns + "TablixCell", new XElement(_ns + "CellContents", item))));
    }

    private XElement GaugeTitle(ReportGroupedGaugeItem gauge, double width, double height) {
        string value = "=" + VbString(gauge.Title);
        if (value.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", gauge.Title, "The gauge title exceeds the RDL expression limit.");
        }
        var run = new XElement(_ns + "TextRun", new XElement(_ns + "Value", value),
            new XElement(_ns + "Style", new XElement(_ns + "FontFamily", gauge.FontFamily),
                new XElement(_ns + "FontSize", "10pt")));
        return new XElement(_ns + "Textbox", new XAttribute("Name", AnonymousName("GaugeTitle")),
            new XElement(_ns + "Paragraphs", new XElement(_ns + "Paragraph", new XElement(_ns + "TextRuns", run))),
            WriteRectangle(new ReportRectangle(0, 0, width, height), gauge.Title));
    }

    private XElement WriteRadialGaugePanel(string fontFamily, string count, string target, string category,
        string minimum, string maximum, string location) {
        string values = $"=CStr({category}) & \"   Count: \" & CStr({count}) & \"   Target: \" & If(IsNothing({target}), \"—\", CStr({target}))";
        if (new[] { values, minimum, maximum }.Any(expression => expression.Length > MaxPositionedExpressionLength)) {
            throw new ReportException("RDL_EXPORT_LIMIT", location, "A gauge expression exceeds the RDL expression limit.");
        }
        var scale = Element("RadialScale", "GaugeScale",
            new XElement(_ns + "GaugePointers", Pointer("#1958A0", count), Pointer("#B04318", target, marker: true)),
            Value("MinimumValue", minimum), Value("MaximumValue", maximum),
            new XElement(_ns + "Radius", 34), new XElement(_ns + "StartAngle", 90), new XElement(_ns + "SweepAngle", 180));
        var dial = Element("RadialGauge", "RadialGauge", new XElement(_ns + "GaugeScales", scale),
            GaugeRectangle(8, 0, 84, 76));
        var label = Element("GaugeLabel", "GaugeValues", new XElement(_ns + "Text", values),
            new XElement(_ns + "Style", new XElement(_ns + "FontFamily", fontFamily), new XElement(_ns + "FontSize", "8pt")),
            GaugeRectangle(3, 76, 94, 24));
        return Element("GaugePanel", "GaugePanel", new XElement(_ns + "AutoLayout", false),
            new XElement(_ns + "RadialGauges", dial), new XElement(_ns + "GaugeLabels", label));

        XElement Element(string type, string name, params object?[] contents) =>
            new(_ns + type, new XAttribute("Name", AnonymousName(name)), contents);

        XElement Value(string element, string expression) =>
            new(_ns + element, new XElement(_ns + "Value", expression));

        XElement Pointer(string color, string expression, bool marker = false) => Element("RadialPointer",
            marker ? "Target" : "Count", Value("GaugeInputValue", "=" + expression),
            new XElement(_ns + "Style", new XElement(_ns + "BackgroundColor", color)),
            new XElement(_ns + "Type", marker ? "Marker" : "Needle"),
            marker ? new XElement(_ns + "Hidden", $"=IsNothing({expression})") : null);
    }

    private XElement[] GaugeRectangle(int left, int top, int width, int height) =>
        [new(_ns + "Left", left), new(_ns + "Top", top), new(_ns + "Width", width), new(_ns + "Height", height)];
}
