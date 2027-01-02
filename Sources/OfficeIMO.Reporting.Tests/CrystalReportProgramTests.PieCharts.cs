using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(3, 30, 2, 4, "Pie chart source or frame")]
    [InlineData(4, 40, 2, 10, "Doughnut chart summary")]
    [InlineData(3, 31, 1, 4, "Pie chart type or subtype")]
    [InlineData(4, 40, 2, 4, "Doughnut chart presentation")]
    public void NativePieChartsRejectUnqualifiedScopeSubtypeAndStyle(byte type, byte subtype, int option, int summaryIndex, string reason) {
        var report = ReadSummaryOperationsReport(reportHeaderExtra: FitToBoxChartWithUnknownStyle(option, summaryIndex,
            SummaryIdentifier, [type, subtype], optionsLength: 280));
        _ = report.Compile(ReportOutputs.ExcelData);
        var failure = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(reason, failure.Message);
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void GroupedPieChartDrawsCountSharesAndExportsAnEditableShape(OfficeChartType type) {
        var report = CreateGroupedPieReport(type);
        using var rows = new DataTable();
        foreach (var column in Assert.Single(report.Datasets).FieldTypes!) rows.Columns.Add(column.Key, column.Value);
        rows.Rows.Add("Later", 8d, 11, "Live");
        rows.Rows.Add("Earlier", 2d, 12, "Live");
        rows.Rows.Add("Later", 6d, 13, "Live");
        rows.Rows.Add("Null values", 6d, DBNull.Value, "Live");
        rows.Rows.Add("Earlier", 100d, 14, "Skip");
        rows.Rows.Add("Later", 4d, 15, "Live");

        var plan = report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report);
        var result = plan.Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        var image = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportImage>());
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out var png));
        var plot = ReadPiePlot(png!);
        Assert.True(plot.Earlier > 300);
        Assert.InRange((double)plot.Later / plot.Earlier, 2.85, 3.15);
        Assert.Equal(0, plot.Zero);
        Assert.Equal(type == OfficeChartType.Doughnut ? (byte)0 : byte.MaxValue, plot.CenterAlpha);

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_CHART_APPEARANCE"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.DoesNotContain(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_CHART_NEGATIVE");
        var doc = XDocument.Load(rdl);
        var ns = doc.Root!.Name.Namespace;
        var shape = Assert.Single(doc.Descendants(ns + "Chart"));
        Assert.Equal("Shape", Assert.Single(shape.Descendants(ns + "Type")).Value);
        Assert.Equal(type.ToString(), Assert.Single(shape.Descendants(ns + "Subtype")).Value);
        Assert.Empty(shape.Descendants(ns + "ChartValueAxes"));
        Assert.Equal("RightCenter", Assert.Single(shape.Descendants(ns + "ChartLegend")).Element(ns + "Position")!.Value);
        var group = Assert.Single(shape.Descendants(ns + "Group"));
        string scope = group.Attribute("Name")!.Value;
        Assert.Equal($"=Count(Fields!Accounts_Identifier.Value, \"{scope}\")", Assert.Single(shape.Descendants(ns + "Y")).Value);
        Assert.Contains("Fields!Accounts_Region.Value", Assert.Single(group.Descendants(ns + "GroupExpression")).Value);
    }

    [Fact]
    public void PieChartReadsTheDeclaredGroupAverageAndRefusesNegativeShares() {
        var native = ReadSummaryOperationsReport(reportHeaderExtra: FitToBoxChartWithUnknownStyle(1, 0,
            SummaryAmount, [3, 30], optionsLength: 280, operation: "Avg"));
        var failure = Assert.Throws<ReportException>(() => native.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Pie chart presentation", failure.Message);

        var average = new ReportRecordSummary(0, SummaryAmount, InGroup: true, ReportSummaryOperation.Average);
        var report = CreateGroupedPieReport(OfficeChartType.Pie, average);
        var plan = report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add("Later", 6d, 1, "Live");
        rows.Rows.Add("Earlier", 1d, 2, "Live");
        rows.Rows.Add("Earlier", 3d, 3, "Live");
        rows.Rows.Add("Earlier", 100d, 4, "Skip");
        var data = new ReportData { Tables = { ["Records"] = rows } };
        var image = Assert.Single(Assert.Single(plan.Prepare(data).Run().Pages).Items.OfType<PlacedReportImage>());
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out var png));
        var plot = ReadPiePlot(png!);
        Assert.InRange((double)plot.Later / plot.Earlier, 2.85, 3.15);

        using var rdl = new MemoryStream();
        var exchange = ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        Assert.Contains(exchange.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_CHART_NEGATIVE"
            && issue.LossKind == OfficeConversionLossKind.Omission);
        var xml = XDocument.Load(rdl);
        var ns = xml.Root!.Name.Namespace;
        var shape = Assert.Single(xml.Descendants(ns + "Chart"));
        string scope = Assert.Single(shape.Descendants(ns + "Group")).Attribute("Name")!.Value;
        Assert.Contains($"Avg(Fields!Accounts_Amount.Value, \"{scope}\")", Assert.Single(shape.Descendants(ns + "Y")).Value);

        // A group without amounts has no average. It leaves a gap and the other groups still print.
        rows.Rows[0][SummaryAmount] = DBNull.Value;
        foreach (var type in new[] { OfficeChartType.Pie, OfficeChartType.ColumnClustered }) {
            var gap = CreateGroupedPieReport(type, average).Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report);
            image = Assert.Single(Assert.Single(gap.Prepare(data).Run().Pages).Items.OfType<PlacedReportImage>());
            Assert.True(OfficePngReader.TryDecode(image.Bytes, out png));
            if (type == OfficeChartType.Pie) Assert.Equal(0, ReadPiePlot(png!).Later);
        }

        rows.Rows[0][SummaryAmount] = -1d;
        Assert.Equal("REPORT_CHART_VALUE", Assert.Throws<ReportException>(() => plan.Prepare(data).Run()).Code);
    }

    private static ReportDocument CreateGroupedPieReport(OfficeChartType type, ReportRecordSummary? summary = null) {
        var source = ReadSummaryOperationsReport();
        var dataset = Assert.Single(source.Datasets);
        var group = dataset.Execution!.Group!;
        summary ??= new ReportRecordSummary(4, SummaryIdentifier, InGroup: true, ReportSummaryOperation.Count);
        var chart = new ReportGroupedChartItem(new(8, 0, 250, 145), dataset.Name, group, summary,
            "Orders by region", "", "", "Arial", null, type, "Orders", showLegend: true, showBackground: false);
        var header = new ReportPositionedBandItem(new(0, 0, 0, 145), [chart]);
        var detail = new ReportPositionedBandItem(new(0, 0, 0, 17), [], dataset.Name);
        var body = new ReportPositionedGroupItem(dataset.Name, [], detail, []);
        var section = new ReportSection(310, 350, 8, 8, 8, 8, 17, [body], new ReportPageBands([header], [], []));
        return new ReportDocument(ReportDocument.CrystalPositionedProfile, [dataset], [section], source.DefaultCulture);
    }

    private static (int Earlier, int Later, int Zero, byte CenterAlpha) ReadPiePlot(OfficeRasterImage png) {
        int[] counts = new int[3];
        int left = png.Width, right = 0, top = png.Height, bottom = 0;
        var palette = OfficeChartStyle.Default.SeriesPalette;
        for (int y = 0; y < png.Height; y++) {
            // For this 250-point chart, the plot ends before the right-hand legend swatches.
            for (int x = 0; x < png.Width * .6; x++) {
                var color = png.GetPixel(x, y);
                for (int index = 0; index < counts.Length; index++) {
                    if (!color.Equals(palette[index])) continue;
                    counts[index]++;
                    left = Math.Min(left, x);
                    right = Math.Max(right, x);
                    top = Math.Min(top, y);
                    bottom = Math.Max(bottom, y);
                    break;
                }
            }
        }
        // The entire disk determines the center even when a ring leaves the center unpainted.
        return (counts[0], counts[1], counts[2], png.GetPixel((left + right) / 2, (top + bottom) / 2).A);
    }
}
