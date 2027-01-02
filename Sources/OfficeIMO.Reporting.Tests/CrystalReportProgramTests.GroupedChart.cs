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
    [InlineData(false)]
    [InlineData(true)]
    public void EditableColumnChartUsesTheNumericGroupKeyForItsCategory(bool usesScaledKey) {
        const string amount = "Accounts.Amount";
        const string currency = "Accounts.Invoice";
        var native = ReadCalculatedNumericGroupReport();
        var data = Assert.Single(native.Datasets);
        var grouping = data.Execution!.Group!;
        var measure = new ReportRecordSummary(2, currency, InGroup: true);
        ReportRecordSummary[] summaries = [measure];
        ReportTextItem[] outputs = [];
        if (usesScaledKey) {
            grouping = grouping with { NumericKey = new CrystalStaticExpression("Scaled", scope =>
                scope.CurrentRecordField(amount) is double value ? value / 2 : null,
                definition: new ReportExpressionDefinition.ScaledNumber(amount, 1, 2)) };
            var matches = CrystalLocalFormulaTests.Compile("Match count", """
                Local NumberVar Position;
                Local NumberVar matches := 0;
                Local NumberVar limit := Length({Accounts.Region});
                For position := 1 To limit Step 1 Do (
                    If ({Accounts.Region}[Position] = "A") Then (matches := matches + 1;)
                    Else (matches := matches;)
                );
                matches
                """, GroupField);
            var count = new ReportRecordSummary(3, "@Match count", InGroup: true) { Calculation = matches };
            summaries = [measure, count];
            var expression = new CrystalStaticExpression(count.Field, scope => scope.GroupSummary(count.Index),
                definition: new ReportExpressionDefinition.RecordAggregate(ReportSummaryOperation.Sum, matches.Definition!,
                    InGroup: true, IsCalculated: true));
            outputs = [new(new(0, 0, 90, 14), [expression], 9)];
        }
        var fields = data.Fields.ToDictionary(item => item.Key, item => item.Value, StringComparer.Ordinal);
        fields.Add(currency, currency);
        var types = data.FieldTypes!.ToDictionary(item => item.Key, item => item.Value, StringComparer.Ordinal);
        types.Add(currency, typeof(decimal));
        var dataset = new ReportDataset(data.Name, fields, types, new ReportRecordExecution(null, grouping, summaries));
        var chart = new ReportGroupedChartItem(new(4, 4, 140, 80), data.Name, grouping, measure,
            "Groups", "Key", "Total", "Arial", 0x375186);
        var header = new ReportPositionedBandItem(new(0, 0, 0, 88), [chart]);
        var detail = new ReportPositionedBandItem(new(0, 0, 0, 16), [], data.Name);
        var footer = new ReportPositionedBandItem(new(0, 0, 0, 16), outputs);
        var body = new ReportPositionedGroupItem(data.Name, [], detail, [footer]);
        var section = new ReportSection(300, 240, 8, 8, 8, 8, body.Rectangle.Height, [body], new ReportPageBands([header], [], []));
        var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, [dataset], [section], CultureInfo.InvariantCulture);

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var category = Assert.Single(document.Descendants(ns + "ChartCategoryHierarchy").Descendants(ns + "ChartMember"));
        string parameter = usesScaledKey ? "Fields!Accounts_Amount.Value" : "Fields!Accounts_Delivered.Value";
        Assert.Contains(parameter, Assert.Single(category.Descendants(ns + "GroupExpression")).Value);
        Assert.Contains(parameter, category.Element(ns + "Label")!.Value);
        Assert.Contains("Accounts_Invoice", Assert.Single(document.Descendants(ns + "ChartDataPointValues").Descendants(ns + "Y")).Value);
        if (usesScaledKey) {
            Assert.Contains(document.Descendants(ns + "TextRun").Select(run => run.Element(ns + "Value")!.Value), expression =>
                expression.Contains("Sum(", StringComparison.Ordinal) && expression.Contains("Len(Replace", StringComparison.Ordinal)
                && expression.Contains("Fields!Accounts_Region.Value", StringComparison.Ordinal));
        }
    }

    [Theory]
    [InlineData(0, "Grouped column chart presentation")]
    [InlineData(2, "A percentage of the report was referenced.")]
    public void NativeGroupedChartChecksTheSummaryBeforeAdmittingPresentation(int summaryIndex, string message) {
        byte[] source = [.. RecordScopedPageLayout(
            headerName: GroupField, headerPool: 0, headerIndex: 0, includeReportHeader: true,
            reportHeaderExtra: GroupedChartWithUnknownStyle(summaryIndex), includePageHeader: false, includeReportFooter: false,
            detailObject: []), .. RankedGroupProgram()];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(source))
        ]));
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 360);
        _ = definition.Compile(ReportOutputs.ExcelData);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(message, failure.Message);
    }

    [Fact]
    public void GroupedChartPlotsSelectedCurrencyTotalsAndExportsAnEditableRankedChart() {
        const string amount = "Accounts.Amount";
        const string title = "Selected balances";
        const string categoryTitle = "Customer";
        const string valueTitle = "Balance";
        const int border = 0x375186;
        var program = Compile(RankedGroupProgram());
        var grouping = program.Dataset.Execution!.Group!;
        var chart = new ReportGroupedChartItem(new ReportRectangle(4, 4, 270, 130), program.Dataset.Name, grouping,
            program.Summaries.Single(sum => sum.Index == 0), title, categoryTitle, valueTitle, "Arial", border);
        var header = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 138), [chart]);
        var detail = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 22), [
            new ReportTextItem(new ReportRectangle(0, 0, 100, 14), [new CrystalStaticExpression(GroupField, GroupField)], 9)
        ], detailDataset: program.Dataset.Name);
        var body = new ReportPositionedGroupItem(program.Dataset.Name, [], detail, []);
        var section = new ReportSection(300, 200, 8, 8, 8, 8, body.Rectangle.Height, [body],
            new ReportPageBands([header], [], []));
        var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, [program.Dataset], [section],
            CultureInfo.GetCultureInfo("en-US"));
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add(amount, typeof(decimal));
        rows.Columns.Add("Accounts.Status", typeof(string));
        rows.Rows.Add("Beta", 50m, "Live");
        rows.Rows.Add("Alpha", 45m, "Live");
        rows.Rows.Add("Zulu", 125m, "Live");
        rows.Rows.Add("Alpha", 55m, "Live");
        rows.Rows.Add("Excluded", 1000m, "Skip");

        var blocked = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf));
        Assert.Equal("REPORT_CHART_PRESENTATION_APPROXIMATION", blocked.Code);
        Assert.Empty(report.Compile(ReportOutputs.ExcelData).Diagnostics);
        var output = report.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive, OfficeLossPolicy.Report)
            .Prepare(new ReportData { Tables = { [program.Dataset.Name] = rows } }).Run();
        Assert.Equal(2, output.PageCount);
        var image = Assert.Single(output.Pages.SelectMany(page => page.Items).OfType<PlacedReportImage>());
        Assert.Equal(new ReportRectangle(12, 12, 270, 130), image.Rectangle);
        Assert.Contains(image, output.Pages[0].Items);

        var expected = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(["Zulu", "Alpha"], [new OfficeSeries(valueTitle, [125d, 100d])])) {
            Name = title,
            Title = title,
            Width = OfficeLength.Points(270),
            Height = OfficeLength.Points(130),
            Style = new OfficeChartStyle() {
                SeriesPalette = [OfficeColor.FromRgb(90, 121, 165)],
                FontFamily = "Arial",
                BorderColor = OfficeColor.FromRgb(55, 81, 134),
                TitleFontFamily = "Arial",
                PlotAreaBackgroundColor = OfficeColor.FromRgb(238, 238, 238),
                ChartBorderWidth = OfficeLength.Points(1),
                ValueGridlineColor = OfficeColor.FromRgb(0, 0, 0),
                ShowCategoryGridlines = false,
                ShowValueGridlines = true
            },
            Layout = new OfficeChartLayout() {
                AxisTextFontFamily = "Arial",
                ShowLegend = false,
                CategoryAxisTitle = categoryTitle,
                ValueAxisTitle = valueTitle
            }
        };
        byte[] expectedImage = OfficeDrawingRasterRenderer.ToPng(OfficeChartDrawingRenderer.Render(expected, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }),
            new OfficeDrawingRasterRenderOptions { Scale = 2 });
        Assert.Equal(expectedImage, image.Bytes);
        var flowImage = Assert.Single(Assert.Single(output.FlowSections).Header.Items.OfType<PlacedReportImage>());
        Assert.Same(image.Bytes, flowImage.Bytes);

        using var rdl = new MemoryStream(new byte[] { 42 });
        var rejection = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, rdl));
        Assert.Contains(rejection.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CHART_APPEARANCE"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());

        using var editable = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(report, editable, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_TOP_GROUP_TIES");
        var xml = XDocument.Load(editable);
        var ns = xml.Root!.Name.Namespace;
        var element = Assert.Single(xml.Descendants(ns + "Chart"));
        Assert.Equal("Records", element.Element(ns + "DataSetName")!.Value);
        Assert.Equal("4pt", element.Element(ns + "Top")!.Value);
        Assert.Equal("#375186", element.Descendants(ns + "Border").Single().Element(ns + "Color")!.Value);
        Assert.Equal("Custom", element.Element(ns + "Palette")!.Value);
        Assert.Equal("#5A79A5", element.Descendants(ns + "ChartCustomPaletteColor").Single().Value);
        var chartGroup = Assert.Single(element.Descendants(ns + "Group"));
        var bodyGroup = Assert.Single(xml.Descendants(ns + "Tablix").Descendants(ns + "Group"),
            group => group.Element(ns + "Filters") is not null);
        Assert.True(XNode.DeepEquals(bodyGroup.Element(ns + "GroupExpressions"), chartGroup.Element(ns + "GroupExpressions")));
        Assert.True(XNode.DeepEquals(bodyGroup.Element(ns + "Filters"), chartGroup.Element(ns + "Filters")));
        Assert.True(XNode.DeepEquals(bodyGroup.Parent!.Element(ns + "SortExpressions"), chartGroup.Parent!.Element(ns + "SortExpressions")));
        Assert.Equal(chartGroup.Descendants(ns + "FilterExpression").Single().Value, element.Descendants(ns + "Y").Single().Value);

        var lead = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 65), []);
        var oversized = new ReportDocument(report.Profile, report.Datasets,
            [section with { PageBands = new ReportPageBands([lead, header], [], []) }], report.DefaultCulture);
        var overflow = Assert.Throws<ReportException>(() => oversized.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report)
            .Prepare(new ReportData { Tables = { [program.Dataset.Name] = rows } }).Run());
        Assert.Equal("REPORT_BAND_OVERFLOW", overflow.Code);
        using var prior = new MemoryStream();
        prior.WriteByte(42);
        var refused = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(oversized, prior, OfficeLossPolicy.Report));
        Assert.Contains(refused.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CHART_SIZE");
        Assert.Equal(new byte[] { 42 }, prior.ToArray());
    }

    private static byte[] GroupedChartWithUnknownStyle(int summaryIndex) {
        byte[] unset = Reference(string.Empty, 0, 0xffff);
        byte[] Unset(int count) => Enumerable.Range(0, count).SelectMany(_ => unset).ToArray();
        return [
            .. Record(0x00b4, Record(0x00b3, Record(0x00ae, Record(0x009e, Dword(500), Dword(200), new byte[8],
                Name(string.Empty), Dword(-1), Record(0x0151), Record(0x0165), Name(string.Empty),
                Dword(0), Dword(0), Name(string.Empty), Dword(-1), Dword(-1)), Dword(0))), Word(1440), Word(1440)),
            .. Record(0x00be, Word(0), Word(0)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), Word(0), Word(0), Name(string.Empty),
                Name(string.Empty), Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]), Unset(14)),
            .. Record(0x00ed, Record(0x00ec, [1, 1, 1, 1], new byte[6], Dword(0), Dword(-1),
                [0, 0, 0, 20, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]), Unset(11)),
            .. Record(0x0009, new byte[32]), .. Record(0x0128), .. Record(0x011c, [0, 0, 1, 0, 2]),
            .. Record(0x011f, Dword(0), Word(1), Reference("Sum of Accounts.Amount", 2, summaryIndex), Dword(1)),
            .. Record(0x0120), .. Record(0x011d),
            .. Record(0x0121, Word(1), Name("Balance"), Enumerable.Range(0, 4).SelectMany(_ => Name(string.Empty)).ToArray(),
                Name("Customer"), Name("Amount"), Name(string.Empty), Name("Arial"), Name("Arial"), Name("Garamond"),
                Enumerable.Range(0, 5).SelectMany(_ => Name("Arial")).ToArray(), new byte[264]),
            .. Record(0x0129), .. Record(0x00b5)
        ];
    }
}
