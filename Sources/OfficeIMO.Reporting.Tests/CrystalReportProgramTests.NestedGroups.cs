using System.Data;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Pdf;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NestedTextGroupsSeparateEqualChildKeysAndKeepAbsoluteRowRangesAndTotals() {
        var definition = NestedGroups();
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add("Accounts.Team", typeof(string));
        rows.Columns.Add("Accounts.Agent", typeof(string));
        rows.Columns.Add("Accounts.Amount", typeof(double));
        rows.Rows.Add("West", "Alpha", "C", 41d);
        rows.Rows.Add("East", "Beta", "A", 31d);
        rows.Rows.Add("East", "Alpha", "B", 21d);
        rows.Rows.Add("East", "Alpha", "A", 11d);
        rows.Rows.Add("East", "Alpha", "A", 12d);
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var result = definition.Compile(ReportOutputs.Xml | ReportOutputs.Json | ReportOutputs.ExcelData).Prepare(options).Run();
        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        var dataset = XDocument.Load(xml).Descendants("Dataset").Single();
        Assert.Equal(116d, Total(dataset));
        Assert.Equal(GroupField, (string?)dataset.Attribute("groupField"));
        var regions = dataset.Element("Groups")!.Elements("Group").ToArray();
        Assert.Equal(new[] { ("East", 0, 4, 75d), ("West", 4, 1, 41d) }, regions.Select(Read));
        var teams = regions.SelectMany(region => region.Element("Groups")!.Elements("Group")).ToArray();
        Assert.Equal(new[] { ("Alpha", 0, 3, 44d), ("Beta", 3, 1, 31d), ("Alpha", 4, 1, 41d) }, teams.Select(Read));
        Assert.Equal(new[] { ("A", 0, 2, 23d), ("B", 2, 1, 21d), ("A", 3, 1, 31d), ("C", 4, 1, 41d) },
            teams.SelectMany(team => team.Element("Groups")!.Elements("Group")).Select(Read));
        using var json = new MemoryStream();
        result.SaveAsDataJson(json);
        var text = Encoding.UTF8.GetString(json.ToArray());
        Assert.Contains("\"groupField\":\"Accounts.Team\",\"groups\":[{\"key\":\"Alpha\",\"startRow\":4,\"rowCount\":1", text);
        Assert.Contains("\"groupField\":\"Accounts.Agent\",\"groups\":[{\"key\":\"A\",\"startRow\":0,\"rowCount\":2", text);
        using var xlsx = new MemoryStream();
        result.SaveAsTabularXlsx(xlsx);
        using var package = new ZipArchive(xlsx, ZipArchiveMode.Read);
        using var sheet = package.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        Assert.Equal(new[] { "11", "12", "21", "31", "41" }, XDocument.Load(sheet).Descendants(ns + "c")
            .Where(cell => ((string?)cell.Attribute("r"))?.StartsWith("D", StringComparison.Ordinal) == true)
            .Skip(1).Select(cell => (string?)cell.Element(ns + "v")));

        static double Total(XElement item) => (double)item.Element("Summaries")!.Elements("Summary").Single();
        static (string, int, int, double) Read(XElement item) => ((string)item.Attribute("key")!,
            (int)item.Attribute("startRow")!, (int)item.Attribute("rowCount")!, Total(item));
    }

    [Theory]
    [InlineData(ReportOutputs.Json)]
    [InlineData(ReportOutputs.Xml)]
    public void NestedTextGroupsBoundRepeatedMetadataOnlyForStructuredOutput(ReportOutputs output) {
        string team = "Accounts." + new string('A', 1024);
        var definition = NestedGroups(team: team);
        using var rows = definition.CreateDataTable("Records");
        for (int i = 0; i < 10; i++) rows.Rows.Add($"Area {i}", "Team", "Agent", 1d);
        var options = new ReportData { MaxWork = 5000 };
        options.Tables["Records"] = rows;
        var error = Assert.Throws<OfficeLimitExceededException>(() => definition.Compile(output).Prepare(options).Run());
        Assert.Equal("REPORT_WORK_LIMIT", error.Code);
        var workbook = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        using var selected = workbook.CopyData("Records");
        Assert.Equal(10, selected.Rows.Count);
    }

    [Theory]
    [InlineData(1, 3, 2)]
    [InlineData(3, 4, 2)]
    [InlineData(3, 3, 1)]
    public void NestedTextGroupsCheckOrderOrdinalSummaryScopeAndLabel(int orderOrdinal, int summaryLevel, int labelOrdinal) {
        var issue = Assert.Throws<ReportException>(() => NestedGroups(orderOrdinal, summaryLevel, labelOrdinal));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
    }

    [Fact]
    public void NestedTextGroupsSumCalculatedCurrencyWithoutFloatingPointConversion() {
        var definition = NestedCurrencyReport();
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add("Accounts.Team", typeof(string));
        rows.Columns.Add("Accounts.Price", typeof(decimal));
        rows.Columns.Add("Accounts.Units", typeof(int));
        rows.Rows.Add("A", "One", 0.0001m, 3);
        rows.Rows.Add("A", "Two", 0.0032m, 2);
        rows.Rows.Add("B", "One", -0.0011m, 2);
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var plan = definition.Compile(ReportOutputs.Xml);
        using var xml = new MemoryStream();
        plan.Prepare(options).Run().SaveAsDataXml(xml);
        xml.Position = 0;
        var totals = XDocument.Load(xml).Descendants("Summary").ToArray();
        Assert.Equal(new[] { 0.0067m, 0.0003m, 0.0064m, -0.0022m, -0.0022m, 0.0045m },
            totals.Where(item => (string?)item.Attribute("field") == "@Extended").Select(item => (decimal)item));
        Assert.Equal(new[] { 5d, 3d, 2d, 2d, 2d, 7d },
            totals.Where(item => (string?)item.Attribute("field") == "Accounts.Units").Select(item => (double)item));
        rows.Clear();
        rows.Rows.Add("A", "One", 922337203685477.5807m, 1);
        rows.Rows.Add("A", "Two", 0.0001m, 1);
        Assert.Equal("REPORT_SUM_RANGE", Assert.Throws<ReportException>(() => plan.Prepare(options).Run()).Code);
        rows.Rows[1][2] = DBNull.Value;
        Assert.Equal("REPORT_SUM_TYPE", Assert.Throws<ReportException>(() => plan.Prepare(options).Run()).Code);
    }

    [Fact]
    public void IntegerGroupsUseNumericOrderAndCountNonNullCurrencyAfterSelection() {
        var definition = XiIntegerReport();
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(10, 4, 20.25m);
        rows.Rows.Add(1, 4, 100m);
        rows.Rows.Add(2, 15, DBNull.Value);
        rows.Rows.Add(2, 4, 2.0001m);
        rows.Rows.Add(2, 4, 4.0003m);
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var run = definition.Compile(ReportOutputs.Xml).Prepare(options).Run();
        using var xml = new MemoryStream();
        run.SaveAsDataXml(xml);
        xml.Position = 0;
        var groups = XDocument.Load(xml).Descendants("Group").ToArray();
        Assert.Equal(new[] { "2", "4", "15", "10", "4" }, groups.Select(item => (string?)item.Attribute("key")));
        Assert.Equal(new[] { 2m, 3.0002m }, groups[0].Element("Summaries")!.Elements("Summary").Select(item => (decimal)item));
        Assert.Equal(new[] { 1m, 20.25m }, groups[3].Element("Summaries")!.Elements("Summary").Select(item => (decimal)item));
        using var selected = run.CopyData("Records");
        Assert.Equal(new[] { 4, 4, 15, 4 }, selected.Rows.Cast<DataRow>().Select(row => (int)row[1]));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
        rows.Rows[0][2] = 0.00001m;
        Assert.Equal("REPORT_SUMMARY_TYPE", Assert.Throws<ReportException>(() =>
            definition.Compile(ReportOutputs.Xml).Prepare(options).Run()).Code);
    }

    [Theory]
    [InlineData(6, 4, 4)]
    [InlineData(1, 6, 8)]
    public void XiCurrencyAggregatesCannotLabelRawCountsOrAveragesAsPercentages(byte operation, int type, int width) {
        byte[] summary = Record(0x007f,
            Record(0x007e, Record(0x0071, Dword(1), Word(type), Word(width), Dword(1), [0], Dword(width)),
                [operation, 0, 0, 0], Reference("Accounts.Price", 0, 1), Reference(string.Empty, 0, 0xffff),
                [0, 1, 0, 0, 0, 0]), Word(1), Word(1));
        byte[] source = [
            .. Definition(Record(0x0064, Word(11), new byte[3]), groupLayout: [], groupName: DeferredLabel(0),
                regionType: CrystalSavedFieldType.Int32),
            .. Field("Price", CrystalSavedFieldType.Currency), .. summary, .. Group(1, compact: true), .. Record(0x00e6)
        ];
        var issue = Assert.Throws<ReportException>(() => Compile(source));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
        Assert.Contains("Percentage summary", issue.Message);
    }

    private static ReportDocument XiIntegerReport() {
        byte[] teamOrder = Formula("Group #2 Order", 5, "if IsNull ({Accounts.Team})\r\nthen 2\r\nelse 2",
            [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], Reference("Accounts.Team", 0, 1), [0, 0, 1, .. new byte[16]]);
        byte[] selection = Formula("Record Selection", 1, "{Accounts.Region} > 1",
            dependency: Reference(GroupField, 0, 0), flags: [0, 0, 1, .. new byte[16]]);
        byte[] contents = [
            .. Definition(Record(0x0064, Word(11), new byte[3]), groupLayout: [], groupName: [.. DeferredLabel(0), .. DeferredLabel(1)],
                regionType: CrystalSavedFieldType.Int32, recordSelection: selection),
            .. Field("Team", CrystalSavedFieldType.Int32), .. Field("Price", CrystalSavedFieldType.Currency), .. teamOrder,
            .. Formula("Section_Visibility", 6, "InRepeatedGroupHeader", flags: [22, .. new byte[5], 1, .. new byte[12]]),
            .. Formula("Selection text", 0, "GroupSelection", [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]),
            .. NativeRecordSummary(6, "Accounts.Price", 2, 4, 4, 1), .. NativeRecordSummary(1, "Accounts.Price", 2, 7, 8, 1),
            .. Group(1, compact: true), .. Record(0x00e6),
            .. Group(6, field: "Accounts.Team", fieldOrdinal: 1, groupLabel: ("Group #2 Name", 1),
                orderName: "@Group #2 Order", compact: true), .. Record(0x00e6)
        ];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(contents))]));
        return CrystalReport.Load(native);
    }

    private static byte[] DeferredLabel(byte level) => Record(0x0079,
        Record(0x0071, Dword(1), Word(11), Word(255), Dword(1), [0], Dword(0x1fffe)), Word(0), [level, 0, 0, 0, 1, 0]);

    private static ReportDocument NestedCurrencyReport() {
        byte[] settings = Record(0x0160, [0, 1, 2, 0, 0, 0, 1, 0, 1, 0, 2, .. new byte[5],
            1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 1, .. new byte[9], 1, 0, 1]);
        byte[] teamOrder = Formula("Group #2 Order", 5, "if IsNull ({Accounts.Team})\r\nthen 2\r\nelse 2",
            [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], Reference("Accounts.Team", 0, 1), [0, 0, 1, .. new byte[16]]);
        byte[] contents = [
            .. Definition(Record(0x0064, Word(11), new byte[3]), groupLayout: [], groupName: [.. DeferredLabel(0), .. DeferredLabel(1)], reportOptions: settings),
            .. Field("Team", CrystalSavedFieldType.String), .. Field("Price", CrystalSavedFieldType.Currency),
            .. Field("Units", CrystalSavedFieldType.Int32), .. teamOrder,
            .. Calculated("Extended", "{Accounts.Price} * {Accounts.Units}", CrystalSavedFieldType.Currency, false, true,
                [Reference("Accounts.Price", 0, 2), Reference("Accounts.Units", 0, 3)]),
            .. new[] { 0, 1, 2 }.SelectMany(level => NativeRecordSummary(0, "Accounts.Units", 3, 6, 8, level)),
            .. new[] { 0, 1, 2 }.SelectMany(level => NativeRecordSummary(0, "@Extended", 7, 7, 8, level, 1)),
            .. Group(1, compact: true), .. Record(0x00e6),
            .. Group(6, field: "Accounts.Team", fieldOrdinal: 1, groupLabel: ("Group #2 Name", 1),
                orderName: "@Group #2 Order", compact: true), .. Record(0x00e6)
        ];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(contents))]));
        return CrystalReport.LoadReport(native, [], useSavedData: false, 360).Definition;
    }

    private static DataTable NestedPrintRows(ReportDocument definition) {
        var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("West", "Alpha", "C", 41d);
        rows.Rows.Add("East", "Beta", "A", 31d);
        rows.Rows.Add("East", "Alpha", "B", 21d);
        rows.Rows.Add("East", "Alpha", "A", 11d);
        rows.Rows.Add("East", "Alpha", "A", 12d);
        return rows;
    }

    [Fact]
    public void KeptLeafMovesWithOnlyItsAncestorsRepeatedAndNoDuplicateTotal() {
        var definition = NestedGroups(print: true, pagination: [(true, false), (true, false), (true, true)],
            pageRecords: [.. Record(0x0066, new byte[3], Dword(360), Dword(360), Dword(360), Dword(360)),
                .. Record(0x018e, Dword(9000), Dword(4500), UnsetTextReferences(4), Word(1))]);
        using var rows = NestedPrintRows(definition);
        var options = new ReportData { Culture = System.Globalization.CultureInfo.InvariantCulture };
        options.Tables["Records"] = rows;
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();

        // B's header would fit on page one. Its detail and subtotal must move with it.
        Assert.Equal(new[] {
            "East Alpha A 23.00",
            "East Alpha B 21.00 44.00 Beta",
            "East Beta A 31.00 31.00 75.00 West Alpha",
            "West Alpha C 41.00 41.00 41.00"
        }, result.Pages.Select(page => string.Join(" ", page.Items.OfType<PlacedReportText>().Select(text => text.Value))));
    }

    [Fact]
    public void NestedBandsReadOneRunningBalanceAtTheFirstAndLastMemberOfEachGroup() {
        var definition = NestedGroups(print: true, runningBalance: true);
        using var rows = NestedPrintRows(definition);
        var data = new ReportData {
            Tables = { ["Records"] = rows }, Culture = System.Globalization.CultureInfo.InvariantCulture
        };
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(data).Run();
        Assert.Equal(new double[] {
            11, 11, 11, 23, 44, 44, 44, 75, 75, 75, 75, 75, 116, 116, 116, 116, 116, 116
        }, result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
            .Select(text => Assert.IsType<double>(text.ScalarValue)));
    }

    [Fact]
    public void NestedBandsPrintChildTotalsBeforeParentTotalsAndRestartAtEachParent() {
        var definition = NestedGroups(print: true);
        using var rows = NestedPrintRows(definition);
        var options = new ReportData { Culture = System.Globalization.CultureInfo.InvariantCulture };
        options.Tables["Records"] = rows;
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.True(result.PageCount > 1);
        Assert.Equal(new[] { "East", "Alpha", "A", "23.00", "B", "21.00", "44.00", "Beta", "A", "31.00",
            "31.00", "75.00", "West", "Alpha", "C", "41.00", "41.00", "41.00" },
            result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Select(text => text.Value));
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var document = PdfDocument.Load(pdf.ToArray());
        Assert.Contains("75.00", document.ExtractText());
        using var rdl = new MemoryStream();
        var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
        Assert.Empty(rdl.ToArray());
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void NestedBandScopeMismatchBlocksPrintButPreservesTabularData(bool badIndex, bool badSummary) {
        var definition = NestedGroups(print: true, badIndex: badIndex, badSummary: badSummary);
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
        definition.Compile(ReportOutputs.ExcelData);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void NestedFontConditionsRequireTheMatchingRootSummaryAndRootBand(int headerIndex) {
        var definition = NestedGroups(print: true, colorHeader: headerIndex);
        definition.Compile(ReportOutputs.ExcelData);
        if (headerIndex != 0) {
            var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
            Assert.Contains("Conditional font", issue.Message);
            return;
        }
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("East", "Alpha", "C", 41d, 999m);
        rows.Rows.Add("West", "Alpha", "C", 14d, 1000m);
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new int?[] { 0xff0000, 0 }, result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
            .Where(item => item.Value is "East" or "West").Select(item => item.Appearance.TextRgb));
    }

    [Fact]
    public void WeeklyGroupsUseSundayAcrossYearsAndRestartWithinEachParent() {
        var definition = NestedGroups(print: true, weeklyInterval: 1);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("West", new DateTime(2024, 1, 1), 41d);
        rows.Rows.Add("East", new DateTime(2024, 1, 7), 31d);
        rows.Rows.Add("East", new DateTime(2024, 1, 6, 23, 59, 59), 21d);
        rows.Rows.Add("East", new DateTime(2023, 12, 31), 11d);
        rows.Rows.Add("East", DBNull.Value, 12d);
        var options = new ReportData { Culture = System.Globalization.CultureInfo.GetCultureInfo("en-GB") };
        options.Tables["Records"] = rows;
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData | ReportOutputs.Xml);
        var result = plan.Prepare(options).Run();
        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        var groups = XDocument.Load(xml).Descendants("Group").ToArray();
        Assert.Equal(new[] { "East", "", "2023-12-31", "2024-01-07", "West", "2023-12-31" },
            groups.Select(group => (string?)group.Attribute("key")));
        Assert.Equal(new[] { "East", "12.00", "31/12/2023", "32.00", "07/01/2024", "31.00", "75.00",
            "West", "31/12/2023", "41.00", "41.00" },
            result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
                .Select(text => text.Value).Where(value => !string.IsNullOrEmpty(value)));
        rows.Rows[1][1] = DateTime.MinValue;
        Assert.Equal("REPORT_GROUP_KEY", Assert.Throws<ReportException>(() => plan.Prepare(options).Run()).Code);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    public void NestedDateTimeGroupRejectsOtherIntervals(int interval) {
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED",
            Assert.Throws<ReportException>(() => NestedGroups(weeklyInterval: (byte)interval)).Code);
    }

    private static ReportDocument NestedGroups(int orderOrdinal = 3, int summaryLevel = 3, int labelOrdinal = 2,
        string team = "Accounts.Team", bool print = false, bool badIndex = false, bool badSummary = false,
        int? colorHeader = null, byte? weeklyInterval = null,
        (bool Repeat, bool Keep)[]? pagination = null, byte[]? pageRecords = null, bool runningBalance = false) {
        string[] fields = weeklyInterval.HasValue ? [GroupField, team] : [GroupField, team, "Accounts.Agent"];
        var orders = fields.SelectMany((field, i) => Formula($"Group #{i + 1} Order", 5,
            "if IsNull ({" + field + "})\r\nthen 2\r\nelse 2", [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8],
            Reference(field, 0, i), [0, 0, 1, .. new byte[16]])).ToArray();
        var labels = fields.SelectMany((_, i) => Record(0x0079,
            Record(0x0071, [0, 0, 0, 1, 0, 11], Word(41), Dword(1), [0, 0, 0], Word(82)),
            Word(0), [(byte)i, 0, 0, 0, 1, 0])).ToArray();
        var definitions = fields.Select((field, i) => Group(i == 2 ? orderOrdinal : i + 1, field: field, fieldOrdinal: i,
            interval: i == 1 ? weeklyInterval ?? 0 : (byte)0, groupLabel: ($"Group #{i + 1} Name", i == 2 ? labelOrdinal : i), orderName: $"@Group #{i + 1} Order")
            .Concat(Record(0x00e6)).ToArray()).ToArray();
        byte[] number = Record(0x00f8, Word(0), [1], Word(1), Word(1), Word(2), [9, 0], Word(0),
            [0], Name(","), Name("."), Name(string.Empty), Word(0), new byte[4], Name("<Default Format>"));
        byte[] color = colorHeader is null ? [] : [
            .. Field("Price", CrystalSavedFieldType.Currency),
            .. CurrencySummary("Accounts.Price", 4, inGroup: true),
            .. PrintCondition("Font_Color", 1, "If Sum ({Accounts.Price}, {" + GroupField + "}) < 1000 Then crRed Else crBlack",
                [Reference("Sum of Accounts.Price", 2, 4)], 1, 3)
        ];
        byte[] balance = runningBalance ? Record(0x0080, Record(0x007e,
            Record(0x0071, Name("Balance"), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]), new byte[4],
            Reference("Accounts.Amount", 0, fields.Length), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(0), Word(0)) : [];
        var bands = fields.Select((field, i) => (badIndex && i == 1 ? 0 : i,
            runningBalance ? StandaloneGroupName("#Balance", 9, 0, number)
                : i == 1 ? StandaloneGroupName("Group #2 Name", 4, i, colorSlot: colorHeader == i ? 8 : null)
                : StandaloneGroupName(field, 0, i, colorSlot: colorHeader == i ? 8 : null),
            runningBalance ? StandaloneGroupName("#Balance", 9, 0, number)
                : StandaloneGroupName("Sum of Accounts.Amount", 2, badSummary && i == 1 ? 0 : fields.Length - 1 - i, number),
            definitions[i])).ToArray();
        return ReadGroupCaption(inHeader: true, producerMajor: 14, groupOrder: orders, groupName: labels,
            groupRecords: definitions.SelectMany(data => data).ToArray(), nestedBands: print ? bands : null,
            pagination: pagination, pageRecords: pageRecords,
            extraProgram: [.. Field(team.Substring("Accounts.".Length),
                weeklyInterval.HasValue ? CrystalSavedFieldType.DateTime : CrystalSavedFieldType.String), .. weeklyInterval.HasValue ? Array.Empty<byte>() : Field("Agent", CrystalSavedFieldType.String),
                .. Field("Amount", CrystalSavedFieldType.Number), .. balance,
                .. new[] { summaryLevel, 2, 1, 0 }.Skip(3 - fields.Length).SelectMany(level => NativeRecordSummary(0, "Accounts.Amount", fields.Length, 6, 8, level)), .. color]);
    }
}
