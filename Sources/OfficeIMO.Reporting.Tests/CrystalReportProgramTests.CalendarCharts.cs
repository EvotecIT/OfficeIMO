using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(3)]
    public void CrystalCalendarChartsPlotBoundMonthlyCountsAndSumsAndExportTheirSeriesTypes(int selectedMonths) {
        bool singleMonth = selectedMonths == 1;
        var program = ReadCalendarMonthProgram();
        var grouping = program.Dataset.Execution!.Group!;
        var line = new ReportGroupedChartItem(new(4, 4, 130, 105), program.Dataset.Name, grouping, program.Summaries[0],
            "Monthly count", "", "", "Arial", null, OfficeChartType.Line, "Shipments", showLegend: true, showBackground: false);
        var area = new ReportGroupedChartItem(new(138, 4, 130, 105), program.Dataset.Name, grouping, program.Summaries[1],
            "Monthly weight", "", "", "Arial", null, OfficeChartType.Area, "Weight", showLegend: !singleMonth, showBackground: false);
        var header = new ReportPositionedBandItem(new(0, 0, 0, 113), [line, area]);
        var detail = new ReportPositionedBandItem(new(0, 0, 0, 17), [], program.Dataset.Name);
        var body = new ReportPositionedGroupItem(program.Dataset.Name, [], detail, []);
        var section = new ReportSection(310, 350, 8, 8, 8, 8, 17, [body], new ReportPageBands([header], [], []));
        var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, [program.Dataset], [section],
            CultureInfo.GetCultureInfo("en-US"));
        using var rows = new DataTable();
        foreach (var column in program.Dataset.FieldTypes!) rows.Columns.Add(column.Key, column.Value);
        rows.Rows.Add("B", new DateTime(2026, 1, 4), 12, 1000d);
        if (selectedMonths > 0) rows.Rows.Add("A", new DateTime(2026, 1, 8), 11, singleMonth ? .15d : 6.25d);
        if (selectedMonths > 1) {
            rows.Rows.Add("A", new DateTime(2025, 1, 4), 13, 9.5d);
            rows.Rows.Add("A", new DateTime(2026, 1, 1), 14, 3.25d);
            rows.Rows.Add("A", new DateTime(2026, 2, 1), 15, DBNull.Value);
        }
        var plan = report.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive, OfficeLossPolicy.Report);
        Assert.Equal(2, plan.Diagnostics.Count(issue => issue.Code == "REPORT_CHART_PRESENTATION_APPROXIMATION"));
        var output = plan.Prepare(new ReportData { Tables = { [program.Dataset.Name] = rows } }).Run();
        var images = Assert.Single(output.Pages).Items.OfType<PlacedReportImage>().ToArray();
        Assert.Equal(new[] { new ReportRectangle(12, 12, 130, 105), new ReportRectangle(146, 12, 130, 105) },
            images.Select(image => image.Rectangle));
        Assert.All(images, image => {
            Assert.True(OfficePngReader.TryDecode(image.Bytes, out var raster));
            Assert.Equal(0, raster!.GetPixel(0, 0).A);
        });
        if (selectedMonths == 0) {
            Assert.All(images, image => Assert.False(HasPlottedSeriesColor(image.Bytes),
                "A chart must leave the plot empty when no record matches the selection."));
        } else {
            if (singleMonth) Assert.True(HasPlottedSeriesColor(images[1].Bytes),
                "A populated singleton Area chart must draw the selected point inside the plot.");
            string[] labels = singleMonth ? ["2026-01"] : ["2025-01", "2026-01", "2026-02"];
            Assert.Equal(ExpectedChart("Monthly count", "Shipments", OfficeChartType.Line, labels,
                singleMonth ? [1d] : [1d, 2d, 1d], showLegend: true), images[0].Bytes);
            Assert.Equal(ExpectedChart("Monthly weight", "Weight", OfficeChartType.Area, labels,
                singleMonth ? [.15d] : [9.5d, 9.5d, 0d], showLegend: !singleMonth), images[1].Bytes);
        }
        var flowImages = Assert.Single(output.FlowSections).Header.Items.OfType<PlacedReportImage>().ToArray();
        Assert.Same(images[0].Bytes, flowImages[0].Bytes);
        Assert.Same(images[1].Bytes, flowImages[1].Bytes);

        using var rdl = new MemoryStream();
        var diagnostics = ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        Assert.Equal(2, diagnostics.Diagnostics.Count(issue => issue.Code == "RDL_EXPORT_CRYSTAL_CHART_APPEARANCE"));
        Assert.Contains(diagnostics.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_CALCULATED_SUM_ORDER");
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var charts = document.Descendants(ns + "Chart").ToArray();
        Assert.Equal(new[] { "Line", "Area" }, charts.Select(chart =>
            Assert.Single(chart.Descendants(ns + "ChartSeries")).Element(ns + "Type")!.Value));
        foreach (var (chart, index) in charts.Select((chart, index) => (chart, index))) {
            var group = Assert.Single(chart.Descendants(ns + "Group"));
            string name = (string)group.Attribute("Name")!;
            var chartValue = Assert.Single(chart.Descendants(ns + "Y")).Value;
            Assert.Contains($"\"{name}\"", chartValue);
            Assert.Contains(index == 0 ? "Count(Fields!Accounts_Identifier.Value" : "Sum(CDbl(Fields!Accounts_Weight.Value)", chartValue);
            Assert.Contains(".Year * 12 +", Assert.Single(group.Descendants(ns + "GroupExpression")).Value);
            string categoryLabel = chart.Descendants(ns + "Label").First().Value;
            Assert.Contains("yyyy-MM", categoryLabel);
            Assert.Contains("ChrW(160)", categoryLabel);
            var marker = Assert.Single(chart.Descendants(ns + "ChartMarker"));
            Assert.Equal("Square", marker.Element(ns + "Type")!.Value);
            Assert.Equal("4pt", marker.Element(ns + "Size")!.Value);
            if (index == 0 || !singleMonth) {
                Assert.Equal("RightCenter", Assert.Single(chart.Descendants(ns + "ChartLegend")).Element(ns + "Position")!.Value);
            }
        }

        static bool HasPlottedSeriesColor(byte[] png) {
            Assert.True(OfficePngReader.TryDecode(png, out var plot));
            var seriesColor = OfficeColor.FromRgb(90, 121, 165);
            return Enumerable.Range(0, plot!.Width).Any(x => Enumerable.Range(0, plot.Height)
                .Any(y => plot.GetPixel(x, y).Equals(seriesColor)));
        }

        static byte[] ExpectedChart(string title, string name, OfficeChartType type, string[] labels, double[] values, bool showLegend) {
            var style = new OfficeChartStyle() {
                SeriesPalette = [OfficeColor.FromRgb(90, 121, 165)],
                FontFamily = "Arial",
                TitleFontFamily = "Arial",
                PlotAreaBackgroundColor = OfficeColor.FromRgb(238, 238, 238),
                ValueGridlineColor = OfficeColor.FromRgb(0, 0, 0),
                ShowCategoryGridlines = false,
                ShowValueGridlines = true,
                ShowBorder = false,
                ShowBackground = false
            };
            var snapshot = new OfficeChartSnapshot(type, new OfficeChartData(labels, [new OfficeSeries(name, values) {
                    ShowMarkers = true,
                    MarkerSize = OfficeLength.Points(4),
                    MarkerShape = OfficeChartMarkerShape.Square
                }])) {
                Name = title,
                Title = title,
                Width = OfficeLength.Points(130),
                Height = OfficeLength.Points(105),
                Style = style,
                Layout = new OfficeChartLayout() { AxisTextFontFamily = "Arial", ShowLegend = showLegend }
            };
            return OfficeDrawingRasterRenderer.ToPng(OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }),
                new OfficeDrawingRasterRenderOptions { Scale = 2 });
        }
    }

    [Theory]
    [InlineData(1, 0, "Calendar chart presentation")]
    [InlineData(1, 2, "Calendar chart summary")]
    [InlineData(2, 0, "Calendar chart source option")]
    public void CrystalCalendarChartValidatesItsSourceBeforePresentation(int option, int summaryIndex, string diagnostic) {
        byte[] report = CalendarMonthContents();
        int producerLength = Record(0x0064, Word(14), new byte[3]).Length;
        byte[] source = [.. report.AsSpan(0, producerLength).ToArray(), .. RecordScopedPageLayout(
            headerName: GroupField, headerPool: 0, headerIndex: 0, includeReportHeader: true,
            reportHeaderExtra: FitToBoxChartWithUnknownStyle(option, summaryIndex, MonthIdentifierField, [1, 10]),
            includePageHeader: false, includeReportFooter: false,
            detailObject: []), .. report.AsSpan(producerLength).ToArray()];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(source))
        ]));
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 360);
        _ = definition.Compile(ReportOutputs.ExcelData);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains(diagnostic, error.Message);
    }

    private static byte[] FitToBoxChartWithUnknownStyle(int option, int summaryIndex, string field, byte[] chartType,
        (string Field, int Index)? average = null, int optionsLength = 278, string operation = "Count") {
        return [
            .. Record(0x00b4, Record(0x00b3, Record(0x00ae, Record(0x009e, Dword(500), Dword(200), new byte[8],
                Name(string.Empty), Dword(-1), Record(0x0151), Record(0x0165), Name(string.Empty),
                Dword(0), Dword(0), Name(string.Empty), Dword(-1), Dword(-1)), Dword(0))), Word(1440), Word(1440)),
            .. Record(0x00be, Word(0), Word(0)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), Word(0), Word(0), Name(string.Empty),
                Name(string.Empty), Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0],
                Dword(1), Dword(1), Name("Fit to box")), UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1), [0, 0, 0, 20, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
                UnsetTextReferences(11)),
            .. Record(0x0009, new byte[32]), .. Record(0x0128), .. Record(0x011c, [0, 0, 1], Word(option)),
            .. Record(0x011f, Dword(0), Word(average.HasValue ? 2 : 1), Reference(operation + " of " + field, 2, summaryIndex),
                average is { } target ? Reference("Avg of " + target.Field, 2, target.Index) : [], Dword(1)),
            .. Record(0x0120), .. Record(0x011d),
            .. Record(0x0121, chartType, Name("Orders"), Enumerable.Range(0, 7).SelectMany(_ => Name(string.Empty)).ToArray(),
                Enumerable.Range(0, 8).SelectMany(_ => Name("MS Shell Dlg")).ToArray(), new byte[optionsLength]),
            .. Record(0x0129), .. Record(0x00b5)
        ];
    }
}
