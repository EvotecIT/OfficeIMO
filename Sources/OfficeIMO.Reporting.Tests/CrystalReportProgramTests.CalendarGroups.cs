using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string MonthDateField = "Accounts.Booked";
    private const string MonthIdentifierField = "Accounts.Identifier";
    private const string MonthAmountField = "Accounts.Weight";

    [Fact]
    public void CrystalCalculatedNumericGroupsKeepTheirOrderAndScopedCalculatedSums() {
        const string delivered = "Accounts.Delivered";
        const string collected = "Accounts.Collected";
        const string amount = "Accounts.Amount";
        var definition = ReadCalculatedNumericGroupReport();
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add(delivered, typeof(DateTime));
        rows.Columns.Add(collected, typeof(DateTime));
        rows.Columns.Add(amount, typeof(double));
        var day = new DateTime(2024, 2, 29);
        rows.Rows.Add("Twelve", day, day.AddDays(-12), -7.5d);
        rows.Rows.Add("Two A", day, day.AddDays(-2), -15.25d);
        rows.Rows.Add("Blank", day, DBNull.Value, DBNull.Value);
        rows.Rows.Add("Zero", day, day, 0d);
        rows.Rows.Add("Two B", day, day.AddDays(2), 3d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        var result = definition.Compile(ReportOutputs.DataXml | ReportOutputs.Pdf).Prepare(options).Run();
        using var output = new MemoryStream();
        result.SaveAsDataXml(output);
        output.Position = 0;
        var groups = XDocument.Load(output).Descendants("Group").ToArray();
        Assert.Equal(new[] { "", "0", "2", "12" }, groups.Select(item => (string)item.Attribute("key")!));
        Assert.Equal(new[] { "Blank", "Zero", "Two A", "Two B", "Twelve" },
            Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<string>(row[GroupField])));
        var text = result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "Totals for :\t", "Totals for 0:\t", "Totals for 2:\t", "Totals for 12:\t" },
            text.Where(item => item.Value.StartsWith("Totals for", StringComparison.Ordinal)).Select(item => item.Value));
        Assert.Equal(new object?[] { null, null, 0d, 0d, 2d, 18.25d, 12d, 7.5d },
            text.Where(item => !item.Value.StartsWith("Totals for", StringComparison.Ordinal)).Select(item => item.ScalarValue));

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var rdlGroup = Assert.Single(document.Descendants(ns + "Group"), item => item.Element(ns + "GroupExpressions") is not null);
        string groupName = (string)rdlGroup.Attribute("Name")!;
        string identity = Assert.Single(rdlGroup.Descendants(ns + "GroupExpression")).Value;
        Assert.Contains("Fields!Accounts_Delivered.Value", identity);
        Assert.Contains("Fields!Accounts_Collected.Value", identity);
        Assert.Equal(identity, Assert.Single(rdlGroup.Parent!.Element(ns + "SortExpressions")!.Descendants(ns + "Value")).Value);
        Assert.Contains(document.Descendants(ns + "TextRun").Select(item => item.Element(ns + "Value")!.Value), expression =>
            expression.Contains("Sum(", StringComparison.Ordinal) && expression.Contains("Fields!Accounts_Amount.Value", StringComparison.Ordinal)
            && expression.Contains($", \"{groupName}\")", StringComparison.Ordinal));
        Assert.DoesNotContain(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_GROUP_ORDER");
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_SUMMARY_PRECISION"
            && diagnostic.Message.Contains("sums", StringComparison.Ordinal));
    }

    [Fact]
    public void CrystalCalculatedNumericGroupChecksTheOrderFormulaOperandOrdinal() {
        var issue = Assert.Throws<ReportException>(() => ReadCalculatedNumericGroupReport(orderOperand: 7));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
        Assert.Contains("Unmatched calculated group direction operand", issue.Message);
    }

    private static ReportDefinition ReadCalculatedNumericGroupReport(int orderOperand = 6) {
        const string key = "@Elapsed days";
        const string cost = "@Absolute cost";
        var summary = Record(0x007f, Record(0x007e,
            Record(0x0071, Dword(1), Word(6), Word(8), Dword(1), [0], Dword(8)),
            new byte[4], Reference(cost, 1, 7), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(1), Word(1));
        return ReadGroupCaption(inHeader: true, producerMajor: 14,
            groupRecords: [.. Group(1, field: key, fieldOrdinal: 6, fieldPool: 1), .. Record(0x00e6)],
            groupOrder: Formula("Group #1 Order", 5, "if IsNull ({" + key + "})\r\nthen 2\r\nelse 2",
                [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], Reference(key, 1, orderOperand), [0, 0, 1, .. new byte[16]]),
            footerObjects: [StandaloneGroupName(key, 1, 6, FormatNumber(0)),
                StandaloneGroupName("Sum of " + cost, 2, 0, FormatNumber(2), left: 1800)],
            extraProgram: [.. Field("Delivered", CrystalSavedFieldType.Date), .. Field("Collected", CrystalSavedFieldType.Date),
                .. Field("Amount", CrystalSavedFieldType.Number),
                .. Calculated("Elapsed days", "Abs({Accounts.Delivered} - {Accounts.Collected})", CrystalSavedFieldType.Number,
                    false, true, [Reference("Accounts.Delivered", 0, 1), Reference("Accounts.Collected", 0, 2)]),
                .. Calculated("Absolute cost", "Abs({Accounts.Amount})", CrystalSavedFieldType.Number,
                    false, true, [Reference("Accounts.Amount", 0, 3)]),
                .. Calculated("Record label", "{" + GroupField + "}", CrystalSavedFieldType.String,
                    false, true, [Reference(GroupField, 0, 0)]), .. summary]);

        static byte[] FormatNumber(int places) => Record(0x00f8, Word(0), [1], Word(1), Word(1), Word(places), [9, 0], Word(0),
            [0], Name(","), Name("."), Name(string.Empty), Word(0), new byte[4], Name("<Default Format>"));
    }

    [Fact]
    public void CrystalCalendarMonthGroupsPreserveOrderedRowsAndScopedTotals() {
        var program = ReadCalendarMonthProgram();
        var label = new CrystalStaticExpression("Id", MonthIdentifierField);
        var textbox = new ReportTextItem(new ReportRectangle(0, 0, 100, 14), [label], 10);
        var detail = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 20), [textbox], program.Dataset.Name);
        var group = new ReportPositionedGroupItem(program.Dataset.Name, [], detail, []);
        var page = new ReportSection(200, 320, 10, 10, 10, 10, 20, [group], new ReportPageBands([], [], []));
        var definition = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [program.Dataset], [page], CultureInfo.InvariantCulture);

        using var rows = new DataTable();
        foreach (var column in program.Dataset.FieldTypes!) rows.Columns.Add(column.Key, column.Value);
        var lateMarch = new DateTime(2026, 3, 31, 16, 0, 0);
        rows.Rows.Add("A", lateMarch, 31, 7d);
        rows.Rows.Add("A", new DateTime(2025, 12, 31), 10, 5d);
        rows.Rows.Add("A", new DateTime(2026, 3, 1), 30, 2d);
        rows.Rows.Add("A", new DateTime(2025, 3, 1), 5, 3d);
        rows.Rows.Add("A", lateMarch.Date.AddHours(8), 32, DBNull.Value);
        rows.Rows.Add("A", DBNull.Value, 99, 11d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { [program.Dataset.Name] = rows } };
        var result = definition.Compile(ReportOutputs.DataXml | ReportOutputs.Pdf).Prepare(options).Run();
        var table = Assert.Single(result.Tables);
        Assert.Equal(new[] { 99, 5, 10, 30, 31, 32 }, table.Rows.Cast<DataRow>().Select(row => (int)row[MonthIdentifierField]));
        Assert.Equal(lateMarch, table.Rows[4][MonthDateField]);
        Assert.Equal(new[] { 99, 5, 10, 30, 31, 32 },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(item => Assert.IsType<int>(item.ScalarValue)));

        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        var dataset = Assert.Single(XDocument.Load(xml).Descendants("Dataset"));
        Assert.Equal(new[] { ("", 0, 1, 11d), ("2025-03", 1, 1, 3d), ("2025-12", 2, 1, 5d), ("2026-03", 3, 3, 9d) },
            dataset.Descendants("Group").Select(item => (
                (string)item.Attribute("key")!, (int)item.Attribute("startRow")!,
                (int)Summary(item, "count"), (double)Summary(item, "sum"))));
        Assert.Equal(28d, (double)Summary(dataset, "sum"));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        const string key = "=If(IsNothing(Fields!Accounts_Booked.Value), 0, CDate(Fields!Accounts_Booked.Value).Year * 12 + CDate(Fields!Accounts_Booked.Value).Month)";
        Assert.Equal(key, Assert.Single(document.Descendants(ns + "GroupExpression")).Value);
        Assert.Equal(key, Assert.Single(document.Descendants(ns + "SortExpression"),
            item => item.Parent!.Parent!.Element(ns + "Group")?.Element(ns + "GroupExpressions") is not null).Element(ns + "Value")!.Value);

        static XElement Summary(XElement scope, string operation) =>
            Assert.Single(scope.Element("Summaries")!.Elements("Summary"), item => (string?)item.Attribute("operation") == operation);
    }

    [Theory]
    [InlineData(12, 4)]
    [InlineData(14, 5)]
    public void CrystalCalendarGroupRejectsUnqualifiedProducerOrInterval(int producer, byte interval) {
        var error = Assert.Throws<ReportException>(() => ReadCalendarMonthProgram(producer, interval));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("group intervals", error.Message);
    }

    [Fact]
    public void CrystalCalendarGroupFormatsItsAuthoredDateCaption() {
        var definition = ReadGroupCaption(inHeader: false, producerMajor: 14,
            groupRecords: [.. Group(1, field: MonthDateField, fieldOrdinal: 1, interval: 4), .. Record(0x00e6)],
            groupOrder: MonthlyOrderFormula(),
            recordSelection: Formula("Record Selection", 1, "{" + GroupField + "} = \"A\"",
                dependency: Reference(GroupField, 0, 0), flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]),
            footerObject: StandaloneGroupName("@Month caption", 1, 6),
            extraProgram: [.. Field("Booked", CrystalSavedFieldType.Date),
                .. Calculated("Month caption", "ToText({" + MonthDateField + "}, \"MMMM yyyy\")", CrystalSavedFieldType.String,
                    hasFormula: false, hasField: true, [Reference(MonthDateField, 0, 1)])]);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add(MonthDateField, typeof(DateTime));
        rows.Rows.Add("A", new DateTime(2026, 12, 31));
        rows.Rows.Add("A", new DateTime(2026, 3, 12));
        rows.Rows.Add("A", new DateTime(2026, 3, 14));
        rows.Rows.Add("A", DBNull.Value);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("fr-FR") };
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new[] { "mars 2026", "décembre 2026" },
            Assert.Single(output.Pages).Items.OfType<PlacedReportText>().Where(item => !string.IsNullOrEmpty(item.Value))
                .Select(item => item.Value));

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_DATE_FORMAT");
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var group = Assert.Single(document.Descendants(ns + "Group"), item => item.Element(ns + "GroupExpressions") is not null);
        string field = $"First(Fields!Accounts_Booked.Value, \"{(string)group.Attribute("Name")!}\")";
        Assert.Contains(document.Descendants(ns + "TextRun").Select(item => item.Element(ns + "Value")!.Value),
            value => value.Contains(field, StringComparison.Ordinal) && value.Contains("MMMM yyyy", StringComparison.Ordinal));
    }

    [Fact]
    public void CrystalCalendarCaptionRequiresCaseSensitiveMonthMask() {
        var error = Assert.Throws<ReportException>(() => ReadCalendarMonthProgram(captionFormat: "mmmm yyyy"));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("ToText date format", error.Message);
    }

    private static CrystalCompiledDefinition ReadCalendarMonthProgram(int producer = 14, byte interval = 4, string? captionFormat = null) =>
        Compile(CalendarMonthContents(producer, interval, captionFormat));

    private static byte[] CalendarMonthContents(int producer = 14, byte interval = 4, string? captionFormat = null) {
        byte[] source = Definition(Record(0x0064, Word(producer), new byte[3]),
            recordSelection: Formula("Record Selection", 1, "{" + GroupField + "} = \"A\"",
                dependency: Reference(GroupField, 0, 0), flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]),
            groupOrder: MonthlyOrderFormula(),
            groupLayout: [.. Group(1, field: MonthDateField, fieldOrdinal: 1, interval: interval), .. Record(0x00e6)]);
        return [.. source, .. Field("Booked", CrystalSavedFieldType.Date),
            .. Field("Identifier", CrystalSavedFieldType.Int32), .. Field("Weight", CrystalSavedFieldType.Number),
            .. Sort(MonthDateField, 1), .. MonthlySummary(6, MonthIdentifierField, 2, 4, 4, inGroup: true),
            .. MonthlySummary(0, MonthAmountField, 3, 6, 8, inGroup: true),
            .. MonthlySummary(0, MonthAmountField, 3, 6, 8, inGroup: false),
            .. (captionFormat is null ? [] : Calculated("Month caption", $"ToText({{{MonthDateField}}}, \"{captionFormat}\")",
                CrystalSavedFieldType.String, hasFormula: false, hasField: true, [Reference(MonthDateField, 0, 1)]))];
    }

    private static byte[] MonthlyOrderFormula() =>
        Formula("Group #1 Order", 5, "if IsNull ({" + MonthDateField + "})\r\nthen 2\r\nelse 2",
            [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], Reference(MonthDateField, 0, 1), [0, 0, 1, .. new byte[16]]);

    private static byte[] MonthlySummary(byte operation, string field, int ordinal, byte type, int width, bool inGroup) =>
        Record(0x007f, Record(0x007e, Record(0x0071, Dword(1), Word(type), Word(width), Dword(1), [0], Dword(width)),
            [operation, 0, 0, 0], Reference(field, 0, ordinal), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(1), Word(inGroup ? 1 : 0));
}
