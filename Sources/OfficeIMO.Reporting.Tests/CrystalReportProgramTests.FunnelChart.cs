using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(1, 4, 140, "Funnel chart presentation")]
    [InlineData(2, 4, 140, "Funnel chart source or frame")]
    [InlineData(1, 0, 140, "Funnel chart summary")]
    [InlineData(1, 4, 141, "Funnel chart type or subtype")]
    public void NativeFunnelValidatesTheGroupedSourceAndSubtypeBeforeAdmittingPresentation(
        int option, int summaryIndex, byte subtype, string message) {
        var report = ReadSummaryOperationsReport(reportHeaderExtra:
            FitToBoxChartWithUnknownStyle(option, summaryIndex, SummaryIdentifier, [14, 128, subtype]));
        _ = report.Compile(ReportOutputs.ExcelData);
        var blocked = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", blocked.Code);
        Assert.Contains(message, blocked.Message);
    }

    [Fact]
    public void GroupedFunnelDrawsTheSelectedCountsInGroupOrderAndExportsAnEditableShape() {
        var source = ReadSummaryOperationsReport();
        var dataset = Assert.Single(source.Datasets);
        var grouping = dataset.Execution!.Group!;
        var count = new ReportRecordSummary(4, SummaryIdentifier, true, ReportSummaryOperation.Count);
        var chart = new ReportGroupedChartItem(new(8, 0, 250, 135), dataset.Name, grouping, count,
            "Orders by stage", "", "", "Arial", null, OfficeChartType.Funnel, "Orders", showLegend: true, showBackground: false);
        var header = new ReportPositionedBandItem(new(0, 0, 0, 135), [chart]);
        var detail = new ReportPositionedBandItem(new(0, 0, 0, 17), [], dataset.Name);
        var body = new ReportPositionedGroupItem(dataset.Name, [], detail, []);
        var section = new ReportSection(310, 350, 8, 8, 8, 8, 17, [body], new ReportPageBands([header], [], []));
        var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, [dataset], [section], source.DefaultCulture);
        using var rows = new DataTable();
        foreach (var column in dataset.FieldTypes!) rows.Columns.Add(column.Key, column.Value);
        rows.Rows.Add("Later", 8d, 11, "Live");
        rows.Rows.Add("Earlier", 2d, 12, "Live");
        rows.Rows.Add("Later", 6d, 13, "Live");
        rows.Rows.Add("Earlier", 100d, 14, "Skip");
        rows.Rows.Add("Earlier", 6d, DBNull.Value, "Live");
        rows.Rows.Add("Later", 4d, 15, "Live");

        var blocked = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf));
        Assert.Equal("REPORT_CHART_PRESENTATION_APPROXIMATION", blocked.Code);
        Assert.Empty(report.Compile(ReportOutputs.ExcelData).Diagnostics);
        var plan = report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report);
        var output = plan.Prepare(new ReportData { Tables = { [dataset.Name] = rows } }).Run();
        var image = Assert.Single(Assert.Single(output.Pages).Items.OfType<PlacedReportImage>());
        Assert.Equal(new ReportRectangle(16, 8, 250, 135), image.Rectangle);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out var png));
        Assert.Equal(0, png!.GetPixel(0, 0).A);
        var earlier = WidestSegment(png, OfficeChartStyle.Default.SeriesPalette[0]);
        var later = WidestSegment(png, OfficeChartStyle.Default.SeriesPalette[1]);
        Assert.True(earlier.Y < later.Y);
        Assert.InRange(earlier.Width, 75, 135);
        Assert.InRange((double)later.Width / earlier.Width, 2.92, 3.08);
        Assert.InRange(Math.Abs(earlier.Center - later.Center), 0, 1);

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_CHART_APPEARANCE"
            && issue.LossKind == OfficeConversionLossKind.Approximation);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var shape = Assert.Single(document.Descendants(ns + "Chart"));
        Assert.Equal("Shape", Assert.Single(shape.Descendants(ns + "Type")).Value);
        Assert.Equal("Funnel", Assert.Single(shape.Descendants(ns + "Subtype")).Value);
        Assert.Empty(shape.Descendants(ns + "ChartValueAxes"));
        var group = Assert.Single(shape.Descendants(ns + "Group"));
        string scope = group.Attribute("Name")!.Value;
        Assert.Equal($"=Count(Fields!Accounts_Identifier.Value, \"{scope}\")", Assert.Single(shape.Descendants(ns + "Y")).Value);
        Assert.Contains("Fields!Accounts_Region.Value", Assert.Single(group.Descendants(ns + "GroupExpression")).Value);

        rows.Clear();
        rows.Rows.Add("Later", 8d, DBNull.Value, "Live");
        var zero = plan.Prepare(new ReportData { Tables = { [dataset.Name] = rows } }).Run();
        var zeroImage = Assert.Single(Assert.Single(zero.Pages).Items.OfType<PlacedReportImage>());
        Assert.True(OfficePngReader.TryDecode(zeroImage.Bytes, out png));
        var firstColor = OfficeChartStyle.Default.SeriesPalette[0];
        Assert.Equal(0, WidestSegment(png!, firstColor).Width);
        Assert.Contains(Enumerable.Range(0, png!.Height), y => Enumerable.Range((int)(png.Width * .7), (int)(png.Width * .3))
            .Any(x => png.GetPixel(x, y).Equals(firstColor)));

        static (int Y, int Width, int Center) WidestSegment(OfficeRasterImage png, OfficeColor color) {
            var best = (Y: 0, Width: 0, Center: 0);
            for (int y = 0; y < png.Height; y++) {
                int first = png.Width, last = -1;
                // The category legend occupies the rightmost portion of the chart.
                for (int x = 0; x < png.Width * .7; x++) {
                    if (!png.GetPixel(x, y).Equals(color)) continue;
                    first = Math.Min(first, x);
                    last = x;
                }
                if (last - first + 1 > best.Width) best = (y, last - first + 1, (first + last) / 2);
            }
            return best;
        }
    }

    [Fact]
    public void FunnelWidthsAndLabelsIgnoreCartesianAxisSettings() {
        var ordinary = Render(new OfficeChartLayout() { ShowLegend = false, ShowDataLabels = true, ShowDataLabelValues = true });
        var bounded = Render(new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelValues = true,
            VerticalAxisMaximum = 2,
            ShowDataLabelsOverMaximum = false,
            HorizontalAxisLogBase = null,
            VerticalAxisLogBase = 10,
            ReverseHorizontalValueAxis = false,
            ReverseVerticalValueAxis = true
        });

        Assert.Equal(new[] { "10", "20" }, LabelText(ordinary));
        Assert.Equal(LabelText(ordinary), LabelText(bounded));
        var stages = Geometry(ordinary);
        Assert.Equal(2, stages.Length);
        Assert.Equal(stages, Geometry(bounded));

        static OfficeDrawing Render(OfficeChartLayout layout) =>
            OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Funnel, new OfficeChartData(["Quoted", "Confirmed"], [new OfficeSeries("Orders", [10, 20])])) {
                Name = "Stages",
                Width = OfficeLength.Points(270),
                Height = OfficeLength.Points(135),
                Style = OfficeChartStyle.Default,
                Layout = layout
            }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });

        static string[] LabelText(OfficeDrawing drawing) => drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        static (double, double, double)[] Geometry(OfficeDrawing drawing) =>
            drawing.Shapes.Where(shape => shape.Shape.Kind == OfficeShapeKind.Polygon)
                .Select(shape => (shape.Y, shape.Shape.Width, shape.Shape.Height)).ToArray();
    }

    [Fact]
    public void FunnelZeroStageUsesTheAuthoredLabelBackgroundForContrast() {
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Funnel, new OfficeChartData(["Quoted"], [new OfficeSeries("Orders", [0])])) {
            Name = "Stages",
            Width = OfficeLength.Points(270),
            Height = OfficeLength.Points(135),
            Style = new OfficeChartStyle() { DataLabelFillColor = OfficeColor.Black },
            Layout = new OfficeChartLayout() { ShowLegend = false, ShowDataLabels = true, ShowDataLabelValues = true }
        };
        var drawing = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        Assert.DoesNotContain(drawing.Shapes, placement => placement.Shape.Kind == OfficeShapeKind.Polygon);
        Assert.Contains(drawing.Shapes, placement => placement.Shape.FillColor == OfficeColor.Black);
        var label = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("0", label.Text);
        Assert.Equal(OfficeColor.White, label.Color);
    }
}
