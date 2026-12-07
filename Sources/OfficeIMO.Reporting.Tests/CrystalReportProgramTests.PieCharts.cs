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
        _ = report.Compile(ReportOutputs.TabularXlsx);
        var failure = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf, OfficeConversionLossPolicy.Allow));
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

        var plan = report.Compile(ReportOutputs.Pdf, OfficeConversionLossPolicy.Allow);
        var result = plan.Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
        var image = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportImage>());
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out var png));
        var plot = ReadPiePlot(png!);
        Assert.True(plot.Earlier > 300);
        Assert.InRange((double)plot.Later / plot.Earlier, 2.85, 3.15);
        Assert.Equal(0, plot.Zero);
        Assert.Equal(type == OfficeChartType.Doughnut ? (byte)0 : byte.MaxValue, plot.CenterAlpha);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_CHART_APPEARANCE"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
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

    private static ReportDefinition CreateGroupedPieReport(OfficeChartType type) {
        var source = ReadSummaryOperationsReport();
        var dataset = Assert.Single(source.Datasets);
        var group = dataset.Execution!.Group!;
        var count = new ReportRecordSummary(4, SummaryIdentifier, InGroup: true, ReportSummaryOperation.Count);
        var chart = new ReportGroupedChartItem(new(8, 0, 250, 145), dataset.Name, group, count,
            "Orders by region", "", "", "Arial", null, type, "Orders", showLegend: true, showBackground: false);
        var header = new ReportPositionedBandItem(new(0, 0, 0, 145), [chart]);
        var detail = new ReportPositionedBandItem(new(0, 0, 0, 17), [], dataset.Name);
        var body = new ReportPositionedGroupItem(dataset.Name, [], detail, []);
        var section = new ReportSection(310, 350, 8, 8, 8, 8, 17, [body], new ReportPageBands([header], [], []));
        return new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [dataset], [section], source.DefaultCulture);
    }

    private static (int Earlier, int Later, int Zero, byte CenterAlpha) ReadPiePlot(OfficeRasterImage png) {
        int[] counts = new int[3];
        int left = png.Width, right = 0, top = png.Height, bottom = 0;
        var palette = OfficeChartStyle.Default.Palette;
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
