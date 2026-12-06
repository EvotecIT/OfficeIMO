using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(2, 4, 0, 120, "Gauge chart presentation")]
    [InlineData(1, 4, 0, 120, "Gauge chart source or frame")]
    [InlineData(2, 4, -1, 120, "Gauge chart series count")]
    [InlineData(2, 0, 4, 120, "Gauge chart summary")]
    [InlineData(2, 4, 1, 120, "Gauge chart summary")]
    [InlineData(2, 4, 0, 121, "Gauge chart type or subtype")]
    public void NativeGaugeValidatesTheTwoOrderedSummaryReferencesAndSubtype(
        int option, int countIndex, int averageIndex, byte subtype, string message) {
        var report = ReadSummaryOperationsReport(reportHeaderExtra: FitToBoxChartWithUnknownStyle(
            option, countIndex, SummaryIdentifier, [12, subtype], averageIndex < 0 ? null : (SummaryAmount, averageIndex)));
        _ = report.Compile(ReportOutputs.TabularXlsx);
        var blocked = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf, OfficeConversionLossPolicy.Allow));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", blocked.Code);
        Assert.Contains(message, blocked.Message);
    }

    [Theory]
    [InlineData(155)]
    [InlineData(240)]
    public void GroupedGaugeKeepsEachCountAndNullableTargetOnOneScaleAndInEditableRdl(int headerHeight) {
        var source = ReadSummaryOperationsReport();
        var dataset = Assert.Single(source.Datasets);
        var group = dataset.Execution!.Group!;
        var count = new ReportRecordSummary(4, SummaryIdentifier, true, ReportSummaryOperation.Count);
        var average = new ReportRecordSummary(0, SummaryAmount, true, ReportSummaryOperation.Average);
        var chart = new ReportGroupedGaugeItem(new(8, 0, 250, 155), dataset.Name, group, count, average,
            "Count versus target", "Arial");
        var header = new ReportPositionedBandItem(new(0, 0, 0, headerHeight), [chart]);
        var detail = new ReportPositionedBandItem(new(0, 0, 0, 17), [], dataset.Name);
        var body = new ReportPositionedGroupItem(dataset.Name, [], detail, []);
        var section = new ReportSection(310, 350, 8, 8, 8, 8, 17, [body], new ReportPageBands([header], [], []));
        var report = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [dataset], [section], source.DefaultCulture);
        using var rows = new DataTable();
        foreach (var column in dataset.FieldTypes!) rows.Columns.Add(column.Key, column.Value);
        rows.Rows.Add("Newest", 10d, 10, "Live");
        rows.Rows.Add("Earlier", -4d, 11, "Live");
        rows.Rows.Add("Middle", DBNull.Value, DBNull.Value, "Live");
        rows.Rows.Add("Newest", 100d, 12, "Skip");
        rows.Rows.Add("Newest", 22d, 13, "Live");

        var blocked = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf));
        Assert.Equal("REPORT_CHART_PRESENTATION_APPROXIMATION", blocked.Code);
        var plan = report.Compile(ReportOutputs.Pdf, OfficeConversionLossPolicy.Allow);
        var result = plan.Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { [dataset.Name] = rows } }).Run();
        var image = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportImage>());
        Assert.Equal(new ReportRectangle(16, 8, 250, 155), image.Rectangle);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out var png));
        Assert.Equal(0, png!.GetPixel(0, 0).A);
        var target = OfficeColor.FromRgb(176, 67, 24);
        var pointer = OfficeColor.FromRgb(25, 88, 160);
        // On the signed scale the negative average is all the way left and the largest average is all the way right.
        Assert.True(ContainsColor(0, 55, target));
        Assert.False(ContainsColor(56, 440, target));
        Assert.True(ContainsColor(441, 499, target));
        Assert.True(ContainsColor(167, 332, pointer));

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_GAUGE_LAYOUT"
            && issue.LossKind == OfficeConversionLossKind.Approximation);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var gauge = Assert.Single(document.Descendants(ns + "GaugePanel"));
        var tablix = Assert.Single(gauge.Ancestors(ns + "Tablix"));
        string scope = Assert.Single(tablix.Descendants(ns + "Group")).Attribute("Name")!.Value;
        var pointers = gauge.Descendants(ns + "RadialPointer").ToArray();
        Assert.Equal(new[] { "Needle", "Marker" }, pointers.Select(item => item.Element(ns + "Type")!.Value));
        Assert.Equal($"=Count(Fields!Accounts_Identifier.Value, \"{scope}\")",
            pointers[0].Element(ns + "GaugeInputValue")!.Element(ns + "Value")!.Value);
        string avg = $"Avg(Fields!Accounts_Amount.Value, \"{scope}\")";
        Assert.Equal("=" + avg, pointers[1].Element(ns + "GaugeInputValue")!.Element(ns + "Value")!.Value);
        Assert.Equal($"=IsNothing({avg})", pointers[1].Element(ns + "Hidden")!.Value);
        Assert.Equal($"{headerHeight}pt", tablix.Element(ns + "Top")!.Value);
        Assert.Equal($"{headerHeight + 107}pt", Assert.Single(tablix.ElementsAfterSelf(ns + "Tablix")).Element(ns + "Top")!.Value);

        bool ContainsColor(int start, int end, OfficeColor color) =>
            Enumerable.Range(90, 173).Any(y => Enumerable.Range(start, end - start + 1).Any(x => png!.GetPixel(x, y).Equals(color)));
    }

    [Fact]
    public void DenseGaugeRetainsEveryCategoryAndTargetInsideItsAuthoredBox() {
        var readings = Enumerable.Range(1, 9).Select(number => new OfficeGaugeReading($"Stage {number}", number, 100 + number)).ToArray();
        var drawing = OfficeChartDrawingRenderer.RenderGauge("Stages", 256.65, 155, readings, OfficeChartStyle.Default,
            System.Globalization.CultureInfo.InvariantCulture, default);
        var labels = drawing.Elements.OfType<OfficeDrawingText>().ToArray();
        foreach (var reading in readings) {
            Assert.Contains(labels, label => label.Text == reading.Category);
            Assert.Contains(labels, label => label.Text == reading.Target!.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
        Assert.Equal(readings.Length, drawing.Shapes.Count(shape => shape.Shape.StrokeColor == OfficeColor.FromRgb(176, 67, 24)));
        Assert.All(labels, label => Assert.True(label.X >= 0 && label.Y >= 0 &&
            label.X + label.Width <= drawing.Width + .001 && label.Y + label.Height <= drawing.Height + .001));
    }
}
