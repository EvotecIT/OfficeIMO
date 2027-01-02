using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportCrossTabTests {
    [Theory]
    [InlineData(36, 0, false)]
    [InlineData(48, 5, false)]
    [InlineData(66, 0, true)]
    public void SignedMatrixKeysStayDistinctOnFixedPages(int width, int padding, bool fits) {
        var label = new ReportCrossTabCellStyle(7, ReportTextAlignment.Left, false, default);
        var layout = new ReportCrossTabLayout(width, 34, 15, 15, label, label, label, "Total", RepeatRowLabels: false, CellPadding: padding);
        var matrix = new ReportCrossTabItem(new ReportRectangle(0, 0, width + 68, 45), "Sales",
            new ReportCrossTab("Records", "Code", "Product", "Amount", Floating: true), layout);
        var fields = new Dictionary<string, string> { ["Code"] = "Code", ["Product"] = "Product", ["Amount"] = "Amount" };
        var section = new ReportSection(165, 100, 5, 5, 5, 5, 45, [matrix], UseStandardFontMetrics: true);
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", fields)],
            [section], CultureInfo.InvariantCulture);
        using var rows = new DataTable();
        rows.Columns.Add("Code", typeof(int));
        rows.Columns.Add("Product", typeof(string));
        rows.Columns.Add("Amount", typeof(double));
        rows.Rows.Add(int.MinValue, "A", 4d);
        rows.Rows.Add(int.MinValue + 1, "A", 9d);
        var options = new ReportData();
        options.Tables["Records"] = rows;
        if (!fits) {
            foreach (var output in new[] { ReportOutputs.Pdf, ReportOutputs.HtmlPages }) {
                var prepared = definition.Compile(output).Prepare(options);
                Assert.Equal("REPORT_CROSS_TAB_KEY_WIDTH", Assert.Throws<ReportException>(() => prepared.Run()).Code);
            }
            var flow = definition.Compile(ReportOutputs.HtmlResponsive | ReportOutputs.ExcelData).Prepare(options).Run();
            var logical = Assert.Single(flow.FlowSections).Body.Select(band => Assert.IsType<ReportFlowTableRow>(band.FlowRow)).ToArray();
            Assert.Equal(int.MinValue, ScalarValues(logical[1]).First());
            Assert.Equal(int.MinValue + 1, ScalarValues(logical[2]).First());
            return;
        }
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlPages).Prepare(options).Run();
        var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
        culture.NumberFormat.NegativeSign = "\u200e-";
        var bidi = definition.Compile(ReportOutputs.HtmlPages)
            .Prepare(options, culture).Run();
        Assert.Contains(bidi.Pages.Single().Items.OfType<PlacedReportText>(), cell => cell.Value == "\u200e-2147483648");

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var reopened = PdfDocument.Load(pdf.ToArray());
        using var html = new MemoryStream();
        result.SaveAsFixedHtml(html);
        foreach (var key in new[] { "-2147483648", "-2147483647" }) {
            Assert.Contains(key, reopened.ExtractText());
            Assert.Contains(key, System.Text.Encoding.UTF8.GetString(html.ToArray()));
        }
    }

    [Fact]
    public void IntegerHeaderMatrixKeepsNullKeysLeadingSumsAndUnsuppressedDetailSpace() {
        var label = new ReportCrossTabCellStyle(7, ReportTextAlignment.Left, false, default);
        var value = new ReportCrossTabCellStyle(7, ReportTextAlignment.Right, false, default, "0.00");
        var layout = new ReportCrossTabLayout(36, 34, 10, 10, label, label, value, "Total", RepeatRowLabels: false) {
            RowTotalsFirst = true, ColumnTotalsFirst = true
        };
        var matrix = new ReportCrossTabItem(new ReportRectangle(0, 0, 104, 30), "Sales",
            new ReportCrossTab("Records", "Code", "Product", "Amount", Floating: true), layout);
        var header = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 5), []);
        var (items, height) = CrystalLayoutReader.PlaceHeaderMatrix(matrix, 35, [header], 15, 5);
        var fields = new Dictionary<string, string> { ["Code"] = "Code", ["Product"] = "Product", ["Amount"] = "Amount" };
        var section = new ReportSection(150, 110, 5, 5, 5, 5, height, items, new ReportPageBands([], [], []));
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", fields)],
            [section], CultureInfo.InvariantCulture);
        using var rows = new DataTable();
        rows.Columns.Add("Code", typeof(int));
        rows.Columns.Add("Product", typeof(string));
        rows.Columns.Add("Amount", typeof(double));
        rows.Rows.Add(42, "A", 4d);
        rows.Rows.Add(DBNull.Value, "B", 8.5d);
        rows.Rows.Add(42, "B", 2d);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelData);
        ReportResult Run() {
            var options = new ReportData();
            options.Tables["Records"] = rows;
            return plan.Prepare(options).Run();
        }

        // 40pt grid + 5pt trailing gap + 5pt page header + 3 x 15pt detail + 5pt report footer.
        var result = Run();
        var page = Assert.Single(result.Pages);
        Assert.Equal(new object?[] { null, "Total", "A", "B", "Total", 14.5d, 4d, 10.5d,
            null, 8.5d, 0d, 8.5d, 42, 6d, 4d, 2d },
            page.Items.OfType<PlacedReportText>().Select(cell => cell.ScalarValue));
        Assert.Equal(4, Assert.Single(result.FlowSections).Body.Count(band => band.FlowRow is not null));
        rows.Rows.Add(42, "B", 1d);
        var continued = Run();
        Assert.Equal(2, continued.PageCount);
        Assert.Empty(continued.Pages[1].Items);
        Assert.Equal(4, Assert.Single(continued.Tables).Rows.Count);

        using var rdl = new MemoryStream();
        var blocked = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report));
        Assert.Contains(blocked.Report.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
        Assert.Empty(rdl.ToArray());
        rows.Rows.Add(42, "C", 1d);
        var wide = Run();
        Assert.Equal(3, wide.PageCount);
        Assert.Equal(new object?[] { "C", 1d, 0d, 1d },
            wide.Pages[1].Items.OfType<PlacedReportText>().Select(cell => cell.ScalarValue));
        Assert.Empty(wide.Pages[2].Items);
        Assert.Equal(4, Assert.Single(wide.FlowSections).Body.Count(band => band.FlowRow is not null));
        foreach (var key in new[] { "C\nWest", "C\rEast", "C West East North" }) {
            rows.Rows[4]["Product"] = key;
            var options = new ReportData { Tables = { ["Records"] = rows } };
            foreach (var mode in new[] { ReportOutputs.Pdf, ReportOutputs.HtmlPages }) {
                var printed = definition.Compile(mode, OfficeLossPolicy.Fail).Prepare(options).Run();
                Assert.True(printed.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
                    .First(cell => Equals(cell.ScalarValue, key)).ClipOverflow);
            }
            var flow = definition.Compile(ReportOutputs.HtmlResponsive | ReportOutputs.ExcelData).Prepare(options).Run();
            var headings = Assert.Single(flow.FlowSections).Body.First(band => band.FlowRow is not null).FlowRow!;
            Assert.Contains(key, ScalarValues(headings));
            Assert.Equal(key, Assert.Single(flow.Tables).Rows[4]["Product"]);
        }
        rows.Rows.RemoveAt(4);
        for (int i = 0; i < 6; i++) rows.Rows.Add(i, "A", 1d);
        var tall = Run();
        Assert.Equal(3, tall.PageCount);
        Assert.Equal(new object?[] { null, "Total", "A", "B", 42, 7d, 4d, 3d },
            tall.Pages[1].Items.OfType<PlacedReportText>().Select(cell => cell.ScalarValue));
        Assert.Empty(tall.Pages[2].Items);
        Assert.Equal(10, Assert.Single(tall.FlowSections).Body.Count(band => band.FlowRow is not null));
    }

    [Fact]
    public void AnnualCrossTabGroupsDatesAndKeepsTheLeadingTotalsAndTheirWidth() {
        var appearance = new ReportTextAppearance(false, 0, null, true, false);
        var label = new ReportCrossTabCellStyle(7, ReportTextAlignment.Left, false, appearance);
        var value = new ReportCrossTabCellStyle(7, ReportTextAlignment.Right, false, appearance, "0.00");
        var layout = new ReportCrossTabLayout(36, 34, 15, 15, label, label, value, "Total", RepeatRowLabels: false) {
            RowTotalsFirst = true,
            ColumnTotalsFirst = true,
            RowTotalWidth = 45
        };
        var matrix = new ReportCrossTabItem(new ReportRectangle(0, 0, 115, 45), "Sales",
            new ReportCrossTab("Records", "Region", "Date", "Amount", Floating: false,
                columnGrouping: ReportCrossTabGrouping.CalendarYear), layout);
        var fields = new Dictionary<string, string> { ["Region"] = "Region", ["Date"] = "Date", ["Amount"] = "Amount" };
        var section = new ReportSection(165, 90, 5, 5, 5, 5, 45, [matrix]);
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", fields)],
            [section], CultureInfo.InvariantCulture);
        using var rows = new DataTable();
        rows.Columns.Add("Region", typeof(string));
        rows.Columns.Add("Date", typeof(DateTime));
        rows.Columns.Add("Amount", typeof(decimal));
        rows.Rows.Add("A", new DateTime(2003, 5, 2), 7m);
        rows.Rows.Add("B", new DateTime(2004, 1, 3), 8m);
        rows.Rows.Add("A", new DateTime(2003, 12, 31, 23, 59, 59), 2m);

        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelData)
            .Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        var logical = Assert.Single(result.FlowSections).Body
            .Select(band => Assert.IsType<ReportFlowTableRow>(band.FlowRow)).ToArray();
        Assert.Equal(new object?[] { null, "Total", 2003, 2004 }, ScalarValues(logical[0]));
        Assert.Equal(new object?[] { "Total", 17m, 9m, 8m }, ScalarValues(logical[1]));
        Assert.Equal(new object?[] { "A", 9m, 9m, 0m }, ScalarValues(logical[2]));
        var cells = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { 36d, 45d, 34d, 34d }, cells.Take(4).Select(cell => cell.Rectangle.Width));
        var table = Assert.Single(result.Tables);
        Assert.Equal(typeof(DateTime), table.Columns["Date"]!.DataType);
        Assert.Equal(new DateTime(2003, 12, 31, 23, 59, 59), table.Rows[2]["Date"]);
    }

    [Theory]
    [InlineData(2, 2, 2)] // Four blank details and the footer exactly fill the remaining ten points.
    [InlineData(2, 3, 3)]
    [InlineData(20, 10, 4)]
    [InlineData(15, 10, 4)] // The six-point header leaves only 69 points for the four details and footer.
    public void MonthlyCrossTabKeepsTypedMonthHeadersAcrossPageTilesAndEditableRdl(int detail, int footer, int expectedPages) {
        var appearance = new ReportTextAppearance(false, 0, null, true, false) { FontFamily = "Arial" };
        var label = new ReportCrossTabCellStyle(7, ReportTextAlignment.Left, false, appearance);
        var monthLabel = label with { NumberFormat = ReportCrossTab.CalendarMonthDateFormat };
        var value = new ReportCrossTabCellStyle(7, ReportTextAlignment.Right, false, appearance, "F2");
        var layout = new ReportCrossTabLayout(32, 34, 15, 15, label, monthLabel, value, "Total", RepeatRowLabels: true) {
            RowTotalsFirst = true,
            ColumnTotalsFirst = true
        };
        var blank = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 6), []);
        var following = new ReportCrossTabPageHeader([blank], 2) {
            TrailingSpace = new ReportCrossTabBlankBands(detail, footer)
        };
        var matrix = new ReportCrossTabItem(new ReportRectangle(0, 0, 100, 45), "Sales",
            new ReportCrossTab("Records", "Region", "Date", "Amount", Floating: true,
                columnGrouping: ReportCrossTabGrouping.CalendarMonth), layout, following);
        var title = new ReportTextItem(new ReportRectangle(0, 0, 100, 12), [new CrystalStaticExpression("Monthly sales")], 8,
            appearance: new ReportTextAppearance { FontFamily = "Arial" });
        var titleBand = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 12), [title]);
        var fields = new Dictionary<string, string> { ["Region"] = "Region", ["Date"] = "Date", ["Amount"] = "Amount" };
        var types = new Dictionary<string, Type> { ["Region"] = typeof(string), ["Date"] = typeof(DateTime), ["Amount"] = typeof(double) };
        var section = new ReportSection(110, 85, 5, 5, 5, 5, 45, [matrix],
            new ReportPageBands([titleBand], [], []), UseStandardFontMetrics: true);
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", fields, types)],
            [section], CultureInfo.InvariantCulture);
        using var rows = new DataTable();
        foreach (var field in types) rows.Columns.Add(field.Key, field.Value);
        rows.Rows.Add("A", new DateTime(2025, 1, 2), 7d);
        rows.Rows.Add("A", new DateTime(2024, 1, 31), .75d);
        rows.Rows.Add("A", new DateTime(2024, 1, 2), 1.25d);
        rows.Rows.Add("A", new DateTime(2024, 2, 29), 4d);

        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelPages)
            .Prepare(new ReportData { Tables = { ["Records"] = rows } });
        var result = prepared.Run();
        var pages = result.Pages.Select(page => page.Items.OfType<PlacedReportText>()
            .Where(item => item.IsFieldHeading && item.ScalarValue is DateTime).ToArray()).ToArray();
        Assert.Equal(expectedPages, pages.Length);
        Assert.All(result.Pages.Skip(2), page => Assert.Empty(page.Items));
        Assert.Collection(pages.Take(2),
            page => Assert.Equal("1/2024", Assert.Single(page).Value),
            page => Assert.Equal(new[] { "2/2024", "1/2025" }, page.Select(item => item.Value)));
        Assert.Equal(new[] { new DateTime(2024, 1, 1), new DateTime(2024, 2, 1), new DateTime(2025, 1, 1) },
            pages.SelectMany(page => page).Select(item => Assert.IsType<DateTime>(item.ScalarValue)));
        Assert.Equal(17, Assert.Single(pages[0]).Rectangle.Top);
        Assert.Equal(17, pages[1][0].Rectangle.Top);
        Assert.Contains(result.Pages[0].Items.OfType<PlacedReportText>(), cell => cell.Value == "Monthly sales" && cell.Rectangle.Top == 5);
        Assert.DoesNotContain(result.Pages[1].Items.OfType<PlacedReportText>(), cell => cell.Value == "Monthly sales");
        Assert.Contains(result.Pages[1].Items.OfType<PlacedReportText>(), cell => cell.Value == "A");
        var logical = Assert.Single(result.FlowSections).Body.Select(band => band.FlowRow!).ToArray();
        Assert.Equal(new object?[] { "A", 13d, 2d, 4d, 7d }, ScalarValues(logical[2]));

        using var workbook = new MemoryStream();
        result.SaveAsLayoutXlsx(workbook, OfficeLossPolicy.Report);
        workbook.Position = 0;
        using var archive = new ZipArchive(workbook, ZipArchiveMode.Read);
        using var worksheet = archive.GetEntry("xl/worksheets/sheet2.xml")!.Open();
        var sheetXml = XDocument.Load(worksheet);
        XNamespace excel = sheetXml.Root!.Name.Namespace;
        double february = new DateTime(2024, 2, 1).ToOADate();
        Assert.Single(sheetXml.Descendants(excel + "c"), cell => (string?)cell.Attribute("t") is null or "n"
            && (string?)cell.Element(excel + "v") == february.ToString(CultureInfo.InvariantCulture));

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGINATION");
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_BLANK_BANDS"
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_DATE_FORMAT"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_SUMMARY_PRECISION"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        var xml = XDocument.Load(rdl);
        XNamespace ns = xml.Root!.Name.Namespace;
        var body = Assert.Single(xml.Descendants(ns + "Body"));
        Assert.Equal("65pt", body.Element(ns + "Height")!.Value);
        var bodyItems = body.Element(ns + "ReportItems")!.Elements().ToArray();
        Assert.Equal(new[] { ns + "Textbox", ns + "Tablix" }, bodyItems.Select(item => item.Name));
        Assert.Equal("Monthly sales", Assert.Single(bodyItems[0].Descendants(ns + "Value")).Value);
        Assert.Equal("12pt", bodyItems[1].Element(ns + "Top")!.Value);
        var columns = Assert.Single(xml.Descendants(ns + "TablixColumnHierarchy"));
        string key = Assert.Single(columns.Descendants(ns + "GroupExpression")).Value;
        Assert.Contains("CObj(New System.DateTime(CDate(", key);
        Assert.Contains(".Year, CDate(", key);
        Assert.EndsWith(".Month, 1)))", key);
        Assert.Equal(key, Assert.Single(columns.Descendants(ns + "SortExpression")).Element(ns + "Value")!.Value);
        Assert.Equal(key, Assert.Single(columns.Descendants(ns + "TextRun"),
            run => run.Element(ns + "Style")?.Element(ns + "Format")?.Value == ReportCrossTab.CalendarMonthDateFormat).Element(ns + "Value")!.Value);
    }

    [Fact]
    public void CrossTabKeepsAnAuthoredTotalColumnWithinThePageWidthTolerance() {
        var source = CreateReport();
        var original = Assert.IsType<ReportCrossTabItem>(Assert.Single(source.Sections[0].Items));
        var matrix = new ReportCrossTabItem(original.Rectangle, original.Name, original.Definition,
            original.Layout with { RowTotalsFirst = true, RowTotalWidth = 100 });
        var section = new ReportSection(119.999, 110, 0, 0, 0, 0, 26, [matrix]);
        var definition = new ReportDocument(source.Profile, source.Datasets, [section], source.DefaultCulture);

        var result = Run(definition, ReportOutputs.Pdf);

        Assert.Equal(2, result.Pages.Count);
        var firstTile = result.Pages[0].Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal("Total", firstTile[1].Value);
        Assert.Equal(100, firstTile[1].Rectangle.Width);
        Assert.Equal("19.00", firstTile[firstTile.Length - 1].Value);
    }

    [Fact]
    public void CrossTabContinuesInBothDirectionsAndKeepsOneEditableTable() {
        var result = Run(CreateReport(), ReportOutputs.Pdf | ReportOutputs.HtmlResponsive);

        Assert.Collection(result.Pages,
            page => AssertPage(page, 25, ["A", "B", "2", "7.50", "0.00", "9", "0.00", "7.50"], "1.1/2", firstTile: true),
            page => AssertPage(page, 25, ["C", "Total", "2", "0.00", "7.50", "9", "0.00", "7.50"], "1.2/2", firstTile: false),
            page => AssertPage(page, 15, ["A", "B", "20", "0.00", "1.25", "Total", "7.50", "8.75"], "2.1/2", firstTile: true),
            page => AssertPage(page, 15, ["C", "Total", "20", "2.75", "4.00", "Total", "2.75", "19.00"], "2.2/2", firstTile: false));

        var flow = Assert.Single(result.FlowSections);
        var logicalRows = flow.Body.Select(band => Assert.IsType<ReportFlowTableRow>(band.FlowRow)).ToArray();
        Assert.Equal(5, logicalRows.Length);
        Assert.All(logicalRows, row => Assert.Equal(5, row.Cells.Count));
        Assert.Equal(new object?[] { null, "A", "B", "C", "Total" }, ScalarValues(logicalRows[0]));
        Assert.Equal(new object?[] { 2, 7.50m, 0m, 0m, 7.50m }, ScalarValues(logicalRows[1]));
        Assert.Equal(new object?[] { "Total", 7.50m, 8.75m, 2.75m, 19m }, ScalarValues(logicalRows[4]));

        var flowOnly = Assert.Single(Run(CreateReport(), ReportOutputs.HtmlResponsive).FlowSections);
        Assert.Equal(logicalRows.SelectMany(ScalarValues), flowOnly.Body.SelectMany(band => ScalarValues(band.FlowRow!)));
    }

    private static ReportCrossTabItem GroupedSalesGrid() {
        var appearance = new ReportTextAppearance(false, 0, null, true, false);
        var label = new ReportCrossTabCellStyle(7, ReportTextAlignment.Left, false, appearance);
        var amount = new ReportCrossTabCellStyle(7, ReportTextAlignment.Right, false, appearance, "$#,##0.00;($#,##0.00)");
        var hierarchy = new ReportCrossTabHierarchyLayout(25, 25, 10,
            [new("Sum", label, amount), new("Avg", label, amount) { NumericDisplayPrecision = 2 }]);
        var layout = new ReportCrossTabLayout(74, 40, 20, 24, label, label, amount, "Total", RepeatRowLabels: true) {
            RowTotalsFirst = true,
            ColumnTotalsFirst = true,
            RowTotalWidth = 45,
            Hierarchy = hierarchy
        };
        var source = new ReportCrossTab("Records", [new("Region"), new("Customer")],
            [new("Date", ReportCrossTabGrouping.CalendarYear), new("Date", ReportCrossTabGrouping.CalendarQuarter)],
            [new("Amount", ReportCrossTabOperation.Sum), new("Amount", ReportCrossTabOperation.Average)]);
        return new ReportCrossTabItem(new ReportRectangle(0, 0, 199, 68), "Grouped sales", source, layout);
    }

    [Fact]
    public void BlankDetailBandsFollowTheWholeGroupedGridAndSplitHeadingsAreRefused() {
        var grid = GroupedSalesGrid();
        var (items, bodyHeight) = CrystalLayoutReader.PlaceHeaderMatrix(grid, grid.Rectangle.Height, [], 4, 10);
        var fields = new Dictionary<string, string> {
            ["Region"] = "Region", ["Customer"] = "Customer", ["Date"] = "Date", ["Amount"] = "Amount"
        };
        using var rows = new DataTable();
        rows.Columns.Add("Region", typeof(string));
        rows.Columns.Add("Customer", typeof(string));
        rows.Columns.Add("Date", typeof(DateTime));
        rows.Columns.Add("Amount", typeof(decimal));
        rows.Rows.Add("A", "A1", new DateTime(2020, 1, 1), 20m);
        rows.Rows.Add("A", "A1", new DateTime(2020, 2, 1), 30m);

        var result = Print(214, 110);
        Assert.Equal(2, result.PageCount);
        Assert.Empty(result.Pages[1].Items);
        var first = result.Pages[0].Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(48, Assert.Single(first, cell => cell.Value == "A").Rectangle.Height);
        Assert.Equal(80, Assert.Single(first, cell => cell.Value == "2020").Rectangle.Width);
        Assert.Equal(9, first.Count(cell => cell.Value == "$50.00"));
        Assert.Equal(9, first.Count(cell => cell.Value == "$25.00"));
        Assert.Equal("REPORT_CROSS_TAB_SPLIT_GROUP", Assert.Throws<ReportException>(() => Print(175, 110)).Code);
        Assert.Equal("REPORT_CROSS_TAB_SPLIT_GROUP", Assert.Throws<ReportException>(() => Print(214, 78)).Code);
        rows.Rows[1]["Region"] = rows.Rows[0]["Region"] = new string('W', 25);
        Assert.Equal("REPORT_CROSS_TAB_KEY_WIDTH", Assert.Throws<ReportException>(() => Print(214, 110)).Code);

        ReportResult Print(double width, double height) {
            var section = new ReportSection(width, height, 5, 5, 5, 5, bodyHeight, items, UseStandardFontMetrics: true);
            var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", fields)],
                [section], CultureInfo.InvariantCulture);
            return report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Fail)
                .Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        }
    }

    [Fact]
    public void ResponsiveMatrixKeepsGroupedMeasureRowsAndTheFullPrintDocument() {
        var template = GroupedSalesGrid();
        var column = template.Layout.ColumnLabel;
        var grid = new ReportCrossTabItem(template.Rectangle, template.Name, template.Definition, template.Layout with {
            ColumnLabel = column with { Appearance = column.Appearance with { TextRgb = 0xf1f5fa } }
        });
        var (items, bodyHeight) = CrystalLayoutReader.PlaceHeaderMatrix(grid, grid.Rectangle.Height, [], 4, 10);
        var fields = new Dictionary<string, string> {
            ["Region"] = "Region", ["Customer"] = "Customer", ["Date"] = "Date", ["Amount"] = "Amount"
        };
        var section = new ReportSection(214, 165, 5, 5, 5, 5, bodyHeight, items, UseStandardFontMetrics: true);
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", fields)],
            [section], CultureInfo.InvariantCulture);
        using var rows = definition.CreateDataTable("Records");
        var date = new DateTime(2020, 1, 1);
        rows.Rows.Add("A&", "X<", date, 10m);
        rows.Rows.Add("A&", "X<", date, 20m);
        rows.Rows.Add("B", "X<", date, 30m);
        var filled = definition.WithData(new ReportData(rows));

        var reading = Save(ReportHtmlLayout.Responsive);
        var table = Assert.Single(reading.Descendants("table"));
        var year = Assert.Single(table.Descendants("th"), cell => (string?)cell.Attribute("scope") == "colgroup");
        Assert.Equal("2020", year.Value);
        Assert.Equal("2", (string?)year.Attribute("colspan"));
        Assert.Contains("background-color:#000", (string?)year.Attribute("style"));
        Assert.Contains("color:#F1F5FA", (string?)year.Element("p")!.Attribute("style"));
        var groups = table.Elements("tbody").ToArray();
        Assert.Equal(new[] { "Total", "A&", "B" }, groups.Select(group => group.Descendants("th").First().Value));
        Assert.Equal("4", (string?)groups[1].Descendants("th").First().Attribute("rowspan"));
        Assert.Equal(2, table.Descendants("th").Count(cell => cell.Value == "X<"));
        Assert.Equal(new[] { "$60.00", "$20.00" }, groups[0].Elements("tr").Select(row => row.Element("td")!.Value));
        var pages = Save(ReportHtmlLayout.Pages).Descendants("section").ToArray();
        Assert.Equal(2, pages.Length);
        Assert.True(pages.SequenceEqual(reading.Descendants("section"), XNode.EqualityComparer));
        Assert.Equal("REPORT_CROSS_TAB_FLOW_HIERARCHY",
            Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Word | ReportOutputs.HtmlResponsive)).Code);

        // White amounts are invisible on the printed page, so the screen must not put a dark background behind them.
        var total = template.Layout.Hierarchy!.Measures[0];
        var hidden = new ReportCrossTabItem(template.Rectangle, template.Name, template.Definition, template.Layout with {
            Hierarchy = template.Layout.Hierarchy with {
                Measures = [total with { Value = total.Value with { Appearance = total.Value.Appearance with { TextRgb = 0xffffff } } },
                    template.Layout.Hierarchy.Measures[1]]
            }
        });
        var (hiddenItems, hiddenHeight) = CrystalLayoutReader.PlaceHeaderMatrix(hidden, hidden.Rectangle.Height, [], 4, 10);
        using var flow = new MemoryStream();
        var conversion = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", fields)],
            [new ReportSection(214, 165, 5, 5, 5, 5, hiddenHeight, hiddenItems, UseStandardFontMetrics: true)], CultureInfo.InvariantCulture)
            .WithData(new ReportData(rows)).SaveAsHtml(flow, new ReportHtmlExportOptions {
                Layout = ReportHtmlLayout.Responsive, LossPolicy = OfficeLossPolicy.Report });
        Assert.Contains(conversion.Diagnostics, item => item.Code == "REPORT_CROSS_TAB_FLOW_HIERARCHY");
        string screen = System.Text.Encoding.UTF8.GetString(flow.ToArray());
        Assert.Contains("color:#FFFFFF;\">$60.00", screen);
        Assert.DoesNotContain("background-color:#000", screen);

        using var rejected = new MemoryStream();
        var limited = definition.WithData(new ReportData(rows) { MaxPages = 1 });
        Assert.Equal("REPORT_PAGE_LIMIT", Assert.Throws<OfficeLimitExceededException>(() => limited.SaveAsHtml(rejected,
            new ReportHtmlExportOptions { Layout = ReportHtmlLayout.Responsive, LossPolicy = OfficeLossPolicy.Report })).Code);
        Assert.Equal(0, rejected.Length);

        XDocument Save(ReportHtmlLayout layout) {
            using var stream = new MemoryStream();
            Assert.False(filled.SaveAsHtml(stream, new ReportHtmlExportOptions { Layout = layout, LossPolicy = OfficeLossPolicy.Fail }).HasLoss);
            stream.Position = 0;
            return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        }
    }

    [Fact]
    public void GroupedCrossTabKeepsMergedHeadingsAndSeparateMeasuresAcrossPageTiles() {
        var matrix = GroupedSalesGrid();
        var section = new ReportSection(172, 78, 5, 5, 5, 5, 68, [matrix]);
        var fields = new Dictionary<string, string> {
            ["Region"] = "Region", ["Customer"] = "Customer", ["Date"] = "Date", ["Amount"] = "Amount"
        };
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", fields)],
            [section], CultureInfo.InvariantCulture);
        using var rows = new DataTable();
        rows.Columns.Add("Region", typeof(string));
        rows.Columns.Add("Customer", typeof(string));
        rows.Columns.Add("Date", typeof(DateTime));
        rows.Columns.Add("Amount", typeof(decimal));
        rows.Rows.Add("A", "A1", new DateTime(2020, 1, 1), 20m);
        rows.Rows.Add("A", "A1", new DateTime(2020, 3, 10), 30m);
        rows.Rows.Add("A", "A2", new DateTime(2020, 4, 1), 8m);
        rows.Rows.Add("A", "A1", new DateTime(2020, 4, 1), -0.01m);
        rows.Rows.Add("A", "A1", new DateTime(2020, 4, 2), 0m);
        rows.Rows.Add("A", "A1", new DateTime(2020, 4, 3), 0m);
        rows.Rows.Add("A", "A1", new DateTime(2020, 4, 4), 0m);

        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelPages, OfficeLossPolicy.Report)
            .Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();

        Assert.Equal(4, result.Pages.Count);
        var firstTile = result.Pages[0].Items.OfType<PlacedReportText>().ToArray();
        var horizontal = result.Pages[1].Items.OfType<PlacedReportText>().ToArray();
        var vertical = result.Pages[2].Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new ReportRectangle(5, 49, 25, 24), Assert.Single(firstTile, cell => cell.Value == "A").Rectangle);
        Assert.Equal(new ReportRectangle(5, 25, 25, 48), Assert.Single(vertical, cell => cell.Value == "A").Rectangle);
        Assert.Equal(new ReportRectangle(124, 5, 40, 10), Assert.Single(firstTile, cell => cell.Value == "2020").Rectangle);
        Assert.Equal(new ReportRectangle(79, 5, 80, 10), Assert.Single(horizontal, cell => cell.Value == "2020").Rectangle);
        Assert.Contains(horizontal, cell => cell.Value == "1/2020");
        Assert.Contains(horizontal, cell => cell.Value == "2/2020");
        var firstTotal = firstTile.Where(cell => cell.ScalarValue is decimal && cell.Rectangle.Left == 79 && cell.Rectangle.Top < 49).ToArray();
        Assert.Equal(new object?[] { 57.99m, 57.99m / 7m }, firstTotal.Select(cell => cell.ScalarValue));
        Assert.Equal(firstTotal[0].Rectangle.Top + firstTotal[0].Rectangle.Height, firstTotal[1].Rectangle.Top);
        var nearZero = Assert.Single(result.Pages[3].Items.OfType<PlacedReportText>(), cell => Equals(cell.ScalarValue, -0.0025m));
        Assert.Equal("$0.00", nearZero.Value);

        var logical = Assert.Single(result.FlowSections).Body.Select(band => Assert.IsType<ReportFlowTableRow>(band.FlowRow)).ToArray();
        Assert.Equal("2020 Total", Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(logical[0].Cells[4]).Items)).Value);
        Assert.Equal(new object?[] { 57.99m, 57.99m / 7m }, logical[1].Cells[3].Select(band =>
            Assert.IsType<PlacedReportText>(Assert.Single(band.Items)).ScalarValue));
        Assert.Equal("REPORT_CROSS_TAB_FLOW_HIERARCHY",
            Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.HtmlResponsive)).Code);

        using var workbook = new MemoryStream();
        Assert.Contains("type or precision", Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(workbook)).Message);
        var conversion = result.SaveAsLayoutXlsx(workbook, OfficeLossPolicy.Report, default);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_DECIMAL_PRECISION");
        workbook.Position = 0;
        using var package = new ZipArchive(workbook, ZipArchiveMode.Read);
        using var worksheet = package.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var xml = XDocument.Load(worksheet);
        XNamespace ns = xml.Root!.Name.Namespace;
        var numbers = xml.Descendants(ns + "c").Where(cell => (string?)cell.Attribute("t") is null or "n").ToArray();
        var sumAddress = numbers.First(cell => (string?)cell.Element(ns + "v") == "57.99").Attribute("r")!.Value;
        var averageAddress = numbers.First(cell => (string?)cell.Element(ns + "v") == "8.28").Attribute("r")!.Value;
        Assert.NotEqual(sumAddress, averageAddress);
        Assert.Equal(sumAddress.TakeWhile(char.IsLetter), averageAddress.TakeWhile(char.IsLetter));
    }

    [Fact]
    public void CrossTabDoesNotSpendWidthOnUnrepeatedLabels() {
        var result = Run(CreateReport(repeatRows: false), ReportOutputs.Pdf);
        var continuation = result.Pages[1].Items.OfType<PlacedReportText>().Where(item => item.Appearance.Frame).ToArray();

        Assert.Equal(new[] { "C", "Total", "0.00", "7.50", "0.00", "7.50" }, continuation.Select(item => item.Value));
        Assert.Equal(6, continuation[0].Rectangle.Left);
    }

    [Fact]
    public void CrossTabReservesSpaceForTheFullPrintDateOnPrimaryTiles() {
        const string date = "2026-08-13";
        var dateText = new ReportTextItem(new ReportRectangle(0, 0, 49.7, 11.05),
            [new TestExpression(_ => date, page: false)], 10);
        var source = CreateReport(followingPageHeader: new ReportCrossTabPageHeader([dateText], 3));
        var header = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 10), []);
        var footerBand = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 10), [
            Text(new ReportRectangle(0, 0, 80, 10), _ => "Footer", repeat: true)
        ]);
        var bands = new ReportPageBands([header], [header], [footerBand]);
        var definition = new ReportDocument(source.Profile, source.Datasets,
            [source.Sections[0] with { PageBands = bands, UseStandardFontMetrics = true }], source.DefaultCulture);

        var result = Run(definition, ReportOutputs.Pdf | ReportOutputs.HtmlResponsive);

        Assert.Equal(6, result.PageCount);
        for (int tile = 0; tile < result.PageCount; tile += 2) {
            var texts = result.Pages[tile].Items.OfType<PlacedReportText>().ToArray();
            var printedDate = Assert.Single(texts, text => text.Value == date);
            var footer = Assert.Single(texts, text => text.Value == "Footer");
            double gridBottom = texts.Where(text => text.Appearance.Frame).Max(text => Bottom(text));
            Assert.Equal(gridBottom + 3, printedDate.Rectangle.Top, 6);
            Assert.True(Bottom(printedDate) < footer.Rectangle.Top);
            Assert.DoesNotContain(result.Pages[tile + 1].Items.OfType<PlacedReportText>(), text => text.Value == date);
        }

        var logical = Assert.Single(result.FlowSections).Body;
        Assert.NotNull(logical[logical.Count - 2].FlowRow);
        Assert.Equal(date, Assert.IsType<PlacedReportText>(Assert.Single(logical[logical.Count - 1].Items)).Value);
        Assert.Single(logical.SelectMany(band => band.Items).OfType<PlacedReportText>(), text => text.Value == date);

        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        using var document = PdfDocument.Load(output.ToArray());
        Assert.Equal(3, document.ExtractText().Split([date], StringSplitOptions.None).Length - 1);

        static double Bottom(PlacedReportText text) => text.Rectangle.Top + text.Rectangle.Height;
    }

    [Fact]
    public void CompanionChartUsesTheSelectedMatrixAndRequiresExplicitPresentationConsent() {
        var source = CreateReport();
        var section = Assert.Single(source.Sections);
        var matrix = Assert.IsType<ReportCrossTabItem>(Assert.Single(section.Items));
        var chart = new ReportCrossTabChartItem(new ReportRectangle(0, 1, 80, 30), matrix.Definition,
            "Sales", "Product", "Amount", "Arial");
        var positionedMatrix = new ReportCrossTabItem(matrix.Rectangle with { Top = 32 },
            "Sales", matrix.Definition, matrix.Layout);
        var definition = new ReportDocument(source.Profile, source.Datasets,
            [section with { Items = [chart, positionedMatrix], BodyHeight = 58 }], source.DefaultCulture);
        const ReportOutputs outputs = ReportOutputs.Pdf | ReportOutputs.HtmlResponsive;

        var failure = Assert.Throws<ReportException>(() => definition.Compile(outputs));
        Assert.Equal("REPORT_CHART_PRESENTATION_APPROXIMATION", failure.Code);
        Assert.Empty(definition.Compile(ReportOutputs.ExcelData).Diagnostics);
        var plan = definition.Compile(outputs, OfficeLossPolicy.Report);
        Assert.Equal(OfficeConversionLossKind.Approximation, Assert.Single(plan.Diagnostics).LossKind);

        using var rows = CreateRows();
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var prepared = plan.Prepare(options);
        var result = prepared.Run();
        Assert.Equal(failure.Code, Assert.Single(result.Diagnostics).Code);
        var image = Assert.Single(result.Pages.SelectMany(page => page.Items).OfType<PlacedReportImage>());
        Assert.Equal(new ReportRectangle(6, 16, 80, 30), image.Rectangle);
        Assert.Contains(image, result.Pages[0].Items);
        var flow = Assert.Single(result.FlowSections);
        var flowImage = Assert.Single(flow.Body.SelectMany(band => band.Items).OfType<PlacedReportImage>());
        Assert.Same(image.Bytes, flowImage.Bytes);
        var matrixHeader = flow.Body.Select(band => band.FlowRow).First(row => row is not null);
        Assert.Equal(new object?[] { null, "A", "B", "C", "Total" }, ScalarValues(matrixHeader!));

        rows.Rows[6]["Amount"] = 10_000m;
        var rejectedChanged = plan.Prepare(options).Run();
        Assert.Equal(image.Bytes, ChartImage(rejectedChanged));
        rows.Rows[0]["Amount"] = 50m;
        Assert.False(image.Bytes.SequenceEqual(ChartImage(plan.Prepare(options).Run())));
        Assert.Equal(image.Bytes, ChartImage(prepared.Run()));

        static byte[] ChartImage(ReportResult run) =>
            Assert.Single(run.Pages.SelectMany(page => page.Items).OfType<PlacedReportImage>()).Bytes;
    }

    [Fact]
    public void CrossTabCountsEveryPhysicalPageAgainstTheRunLimit() {
        var failure = Assert.Throws<OfficeLimitExceededException>(() => Run(CreateReport(), ReportOutputs.Pdf, maxPages: 3));
        Assert.Equal("REPORT_PAGE_LIMIT", failure.Code);
    }

    [Fact]
    public void AFullCrossTabRunStopsBeforeMeasuringTheNextSection() {
        var source = CreateReport();
        var tooLate = Text(new ReportRectangle(0, 0, 80, 10),
            _ => throw new InvalidOperationException("The next section must not be measured."), repeat: false);
        var following = new ReportSection(92, 90, 6, 5, 6, 5, 0, [], new ReportPageBands([tooLate], [], []));
        var definition = new ReportDocument(source.Profile, source.Datasets, [source.Sections[0], following], source.DefaultCulture);

        var failure = Assert.Throws<OfficeLimitExceededException>(() => Run(definition, ReportOutputs.Pdf, maxPages: 4));
        Assert.Equal("REPORT_PAGE_LIMIT", failure.Code);
    }

    private static void AssertPage(ReportPage page, double gridTop, string[] texts, string footer, bool firstTile) {
        var items = page.Items.OfType<PlacedReportText>().ToArray();
        var grid = items.Where(item => item.Appearance.Frame).ToArray();
        Assert.Equal(texts, grid.Select(item => item.Value));
        Assert.Equal(gridTop, grid[0].Rectangle.Top);
        Assert.Equal(26, grid[0].Rectangle.Left);
        Assert.Contains(items, item => item.Value == "Always");
        Assert.Contains(items, item => item.Value == "Header " + footer);
        Assert.Equal(firstTile, items.Any(item => item.Value == "Primary"));
        Assert.Contains(items, item => item.Value == footer);
    }

    private static IEnumerable<object?> ScalarValues(ReportFlowTableRow row) =>
        row.Cells.Select(cell => Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(cell).Items)).ScalarValue);

    private static ReportDocument CreateReport(bool repeatRows = true, ReportCrossTabPageHeader? followingPageHeader = null) {
        var appearance = new ReportTextAppearance(false, 0, null, true, false);
        var label = new ReportCrossTabCellStyle(7, ReportTextAlignment.Left, false, appearance);
        var value = new ReportCrossTabCellStyle(7, ReportTextAlignment.Right, false, appearance, "0.00");
        var layout = new ReportCrossTabLayout(20, 28, 10, 16, label, label, value, "Total", repeatRows);
        var matrix = new ReportCrossTabItem(new ReportRectangle(0, 10, 80, 26), "Sales",
            new ReportCrossTab("Records", "Region", "Product", "Amount", Floating: false), layout, followingPageHeader);
        var header = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 10), [
            Text(new ReportRectangle(0, 0, 24, 10), _ => "Primary", repeat: false),
            Text(new ReportRectangle(24, 0, 24, 10), _ => "Always", repeat: true),
            Text(new ReportRectangle(48, 0, 32, 10), scope => "Header " + PageLabel(scope), repeat: true, page: true)
        ]);
        var footer = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 10), [
            Text(new ReportRectangle(0, 0, 80, 10), PageLabel, repeat: true, page: true)
        ]);
        var section = new ReportSection(92, 90, 6, 5, 6, 5, 36, [matrix],
            new ReportPageBands([header], [header], [footer], RequiresPageScope: true, FooterRequiresPageCount: true,
                FirstPageHeaderRequiresPageCount: true, HeaderRequiresPageCount: true));
        var fields = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["Region"] = "Region", ["Product"] = "Product", ["Amount"] = "Amount", ["Include"] = "Include"
        };
        var execution = new ReportRecordExecution((row, _, _) => row["Include"] is true, null, []);
        var dataset = new ReportDataset("Records", fields, Execution: execution);
        return new ReportDocument(ReportDocument.CrystalPositionedProfile, [dataset], [section], CultureInfo.InvariantCulture);
    }

    private static string PageLabel(ReportScope scope) => FormattableString.Invariant(
        $"{scope.PageNumber}.{scope.HorizontalPageNumber}/{scope.PageCount ?? throw new InvalidOperationException("The final page count must be known.")}");

    private static ReportTextItem Text(ReportRectangle rectangle, Func<ReportScope, object?> evaluate, bool repeat, bool page = false) =>
        new(rectangle, [new TestExpression(evaluate, page)], 7) { RepeatOnHorizontalPages = repeat };

    private sealed class TestExpression(Func<ReportScope, object?> evaluate, bool page) : ReportExpression("test") {
        internal override bool DependsOnPage => page;
        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) => evaluate(scope);
    }

    private static ReportResult Run(ReportDocument definition, ReportOutputs outputs, int maxPages = 20) {
        using var rows = CreateRows();
        var options = new ReportData { MaxPages = maxPages };
        options.Tables["Records"] = rows;
        return definition.Compile(outputs).Prepare(options).Run();
    }

    private static DataTable CreateRows() {
        var rows = new DataTable("Records");
        rows.Columns.Add("Region", typeof(int));
        rows.Columns.Add("Product", typeof(string));
        rows.Columns.Add("Amount", typeof(decimal));
        rows.Columns.Add("Include", typeof(bool));
        rows.Rows.Add(20, "C", 2.75m, true);
        rows.Rows.Add(2, "A", 5.25m, true);
        rows.Rows.Add(9, "B", 7.50m, true);
        rows.Rows.Add(2, "A", 2.25m, true);
        rows.Rows.Add(9, "B", DBNull.Value, true);
        rows.Rows.Add(20, "B", 1.25m, true);
        rows.Rows.Add(9, "A", 99m, false);
        return rows;
    }
}
