using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeDateAndTextSortsOrderTheSelectedRecordsInDataAndPrint(bool calendarDate) {
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 3), flags: flags);
        var source = DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, recordSelection: selection, extraFields: [
            .. Field("Date", calendarDate ? CrystalSavedFieldType.Date : CrystalSavedFieldType.DateTime),
            .. Field("Filter", CrystalSavedFieldType.String),
            .. Field("Priority", CrystalSavedFieldType.Number)
        ]);
        var program = Compile([.. source, .. Sort("Items.Date", 2), .. Sort("Items.Label", 1, 1), .. Sort("Items.Priority", 4)], promptLength: 16);
        var text = new ReportTextItem(new ReportRectangle(0, 0, 50, 14), [new CrystalStaticExpression("Code", "Items.Code")], 10);
        var detail = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 20), [text], "Records");
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 20, [detail], new ReportPageBands([], [], []), UseStandardFontMetrics: true);
        var definition = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [program.Dataset], [section],
            CultureInfo.InvariantCulture, parameters: program.Parameters);
        var plan = definition.Compile(ReportOutputs.DataJson | ReportOutputs.Pdf);
        using var rows = new DataTable();
        foreach (var field in program.Dataset.FieldTypes!) rows.Columns.Add(field.Key, field.Value);
        var morning = new DateTime(2026, 12, 4, 8, 0, 0);
        var afternoon = morning.AddHours(8);
        rows.Rows.Add(1, "Canadian", afternoon, "Use", 1d);
        rows.Rows.Add(2, "Canadian", morning, "Use", 2d);
        rows.Rows.Add(3, "C-Gate", morning, "Use", 2d);
        rows.Rows.Add(4, "C-Gate", morning, "Use", 1d);
        rows.Rows.Add(5, "C-Gate", morning, "Use", 1d);
        rows.Rows.Add(6, "A", DBNull.Value, "Use", 0d);
        rows.Rows.Add(7, "Z", DBNull.Value, "Exclude", double.NaN);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = plan.Prepare(options);
        var result = prepared.Run();
        int[] expected = calendarDate ? [6, 4, 5, 3, 1, 2] : [6, 4, 5, 3, 2, 1];
        Assert.Equal(expected, Ids(Assert.Single(result.Tables)));
        Assert.Equal(expected, result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
            .Select(item => Assert.IsType<int>(item.ScalarValue)));
        Assert.Equal(new[] { 1, 2, 3, 4, 5, 6, 7 }, Ids(rows));
        Assert.Equal(expected, Ids(Assert.Single(prepared.Run().Tables)));

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SORT_ORDER");
        var xml = XDocument.Load(rdl);
        var ns = xml.Root!.Name.Namespace;
        var aliases = xml.Descendants(ns + "Field").ToDictionary(field => field.Element(ns + "DataField")!.Value,
            field => field.Attribute("Name")!.Value);
        var sortExpressions = Assert.Single(xml.Descendants(ns + "SortExpressions"));
        var dateField = $"Fields!{aliases["Items.Date"]}.Value";
        Assert.Equal(new[] {
                (calendarDate ? $"=If(IsNothing({dateField}), Nothing, CObj(CDate({dateField}).Date))" : "=" + dateField, "Ascending"),
                ($"=Fields!{aliases["Items.Label"]}.Value", "Descending"), ($"=Fields!{aliases["Items.Priority"]}.Value", "Ascending")
            },
            sortExpressions.Elements(ns + "SortExpression").Select(sort => (sort.Element(ns + "Value")!.Value, sort.Element(ns + "Direction")!.Value)));

        static IEnumerable<int> Ids(DataTable table) => table.Rows.Cast<DataRow>().Select(row => (int)row["Items.Code"]);
    }

    [Fact]
    public void NativeNumericOrderDrivesRunningTotalsAfterSelection() {
        var program = Compile([.. CalculatedRunningReport(), .. Sort("Items.Credit", 2, 1)], promptLength: 16);
        var running = Assert.Single(program.RunningSums).Expression;
        var item = new ReportTextItem(new ReportRectangle(0, 0, 75, 14), [running], 10, numberFormat: "F2");
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 20), [item], "Records");
        var section = new ReportSection(200, 100, 5, 5, 5, 5, 20, [band]);
        var report = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [program.Dataset], [section], CultureInfo.InvariantCulture,
            parameters: program.Parameters);
        using var rows = new DataTable();
        foreach (var field in program.Dataset.FieldTypes!) rows.Columns.Add(field.Key, field.Value);
        rows.Rows.Add(9d, "Use", 1d, 0d);
        rows.Rows.Add(500d, "Ignore", 10d, 0d);
        rows.Rows.Add(3d, "Use", 2d, 0d);
        rows.Rows.Add(5d, "Use", 2d, 0d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var printed = report.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages.SelectMany(page => page.Items).OfType<PlacedReportText>();
        Assert.Equal(new object[] { 1d, 4d, 12d }, printed.Select(item => item.ScalarValue));
    }

    [Fact]
    public void NativeRecordSortOrdersDetailsInsideEachAuthoredGroup() {
        var program = Compile([.. Definition(PrinterSettings()), .. Field("Code", CrystalSavedFieldType.Int32), .. Sort("Accounts.Code", 1, 1)]);
        var definition = new ReportDefinition("Crystal-Classic-Records", [program.Dataset], [], CultureInfo.InvariantCulture);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add("Accounts.Code", typeof(int));
        rows.Rows.Add("West", 3);
        rows.Rows.Add("East", 1);
        rows.Rows.Add("West", 5);
        rows.Rows.Add("East", 2);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        var result = definition.Compile(ReportOutputs.DataJson).Prepare(options).Run();
        Assert.Equal(new[] { ("East", 2), ("East", 1), ("West", 5), ("West", 3) },
            Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => ((string)row[GroupField], (int)row["Accounts.Code"])));
    }

    [Fact]
    public void NativeSingleCharacterSortUsesCrystalCaseAndPunctuationOrder() {
        byte[] character = Record(0x0073, Record(0x0072, Record(0x0071, Name("Symbol"), [11, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 4])));
        var program = Compile([.. DeclarativeDefinition(extraFields: character), .. Sort("Items.Symbol", 2)], promptLength: 16);
        var definition = new ReportDefinition("Crystal-Classic-Records", [program.Dataset], [], CultureInfo.InvariantCulture,
            parameters: program.Parameters);
        using var rows = new DataTable();
        foreach (var field in program.Dataset.FieldTypes!) rows.Columns.Add(field.Key, field.Value);
        foreach (string? value in new[] { "b", "B", ":", "1", "a", "A", "_", " ", "", null }) rows.Rows.Add((short)0, "", value);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.DataJson).Prepare(options).Run();
        Assert.Equal(new[] { null, "", " ", ":", "_", "1", "A", "B", "a", "b" },
            Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => row["Items.Symbol"] as string));
    }

    [Theory]
    [InlineData(true, 0, false, "Unsupported record sort value type")]
    [InlineData(false, 2, false, "Record sort direction or duplicate key")]
    [InlineData(false, 0, true, "Record sort direction or duplicate key")]
    public void NativeSortRejectsUnqualifiedKeys(bool memo, int direction, bool duplicate, string reason) {
        byte[] sort = Sort("Items.Label", 1, direction);
        var failure = Assert.Throws<ReportException>(() => Compile(
            [.. DeclarativeDefinition(memoLabel: memo), .. sort, .. (duplicate ? sort : [])], promptLength: 16));
        Assert.Contains(reason, failure.Message);
    }

    private static byte[] Sort(string field, int ordinal, int direction = 0) {
        byte[] record = Record(0x0029, Reference(field, 0, ordinal), [(byte)direction]);
        record[3] = 1;
        return record;
    }
}
