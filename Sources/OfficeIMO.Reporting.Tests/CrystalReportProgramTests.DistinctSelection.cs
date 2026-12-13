using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void DistinctSelectionPrunesEmptyParentsButKeepsPreFilterTotalsAtEveryLevel() {
        var definition = DistinctSelectionReport();
        using var rows = definition.CreateDataTable("Records");
        var day = new DateTime(2023, 12, 31);
        rows.Rows.Add("East", "A", "B", "C", "D", "Visible", "Low", 2, day, 20d);
        rows.Rows.Add("East", "A", "B", "C", "D", "Visible", "Low", 1, day, 10d);
        rows.Rows.Add("East", "A", "B", "C", "D", "Visible", "Top", 2, day, 30d);
        rows.Rows.Add("East", "A", "B", "C", "D", "Hidden", "Low", 3, day, 40d);
        rows.Rows.Add("East", "A", "B", "C", "D", "Hidden", "Low", 3, day, 50d);
        rows.Rows.Add("East", "A", "B", "C", "D", "Hidden", "Low", DBNull.Value, day, 60d);
        rows.Rows.Add("West", "A", "B", "C", "D", "Visible", "Low", 2, day, 70d);
        rows.Rows.Add("West", "A", "B", "C", "D", "Visible", "Low", 1, day.AddDays(1), 80d);
        rows.Rows.Add("Skip", "A", "B", "C", "D", "Visible", "Low", 1, day, 90d);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var result = definition.Compile(ReportOutputs.DataXml | ReportOutputs.Pdf).Prepare(options).Run();
        using var data = result.CopyData("Records");
        Assert.Equal(new[] { 1, 2, 2 }, data.Rows.Cast<System.Data.DataRow>().Select(row => (int)row[7]));
        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        var dataset = XDocument.Load(xml).Descendants("Dataset").Single();
        Assert.Equal(280d, (double)dataset.Element("Summaries")!.Elements("Summary").Single());
        var groups = dataset.Descendants("Group").ToArray();
        Assert.Equal(new[] { "East", "A", "B", "C", "D", "Visible", "Low", "Top" }, groups.Select(item => (string?)item.Attribute("key")));
        Assert.Equal(new[] { 210d, 210d, 210d, 210d, 210d, 2d, 30d, 30d },
            groups.Select(item => (double)item.Element("Summaries")!.Elements("Summary").Single()));
        var page = Assert.Single(result.Pages);
        Assert.Equal(841.9, page.Width, 2);
        Assert.Equal(594.95, page.Height, 2);
        Assert.Equal(groups.Select(item => (string?)item.Attribute("key")),
            page.Items.OfType<PlacedReportText>().Select(item => item.Value));
    }

    [Fact]
    public void DistinctSelectionKeepsGroupOrderForFloatingPointSumsEvenAcrossHiddenChildren() {
        var definition = DistinctSelectionReport(predicate: "> 1");
        using var rows = definition.CreateDataTable("Records");
        var day = new DateTime(2023, 10, 4);
        rows.Rows.Add("East", "A", "B", "C", "D", "Alpha", "First", 1, day, 1e16);
        rows.Rows.Add("East", "A", "B", "C", "D", "Beta", "First", 2, day, 1d);
        rows.Rows.Add("East", "A", "B", "C", "D", "Alpha", "First", 3, day, -1e16);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var result = definition.Compile(ReportOutputs.DataXml).Prepare(options).Run();
        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        var dataset = XDocument.Load(xml).Descendants("Dataset").Single();
        Assert.Equal(2, dataset.Descendants("Row").Count());
        Assert.Equal(1d, (double)dataset.Element("Summaries")!.Elements("Summary").Single());
        var parent = dataset.Descendants("Group").First();
        Assert.Equal(1d, (double)parent.Element("Summaries")!.Elements("Summary").Single());
    }

    [Theory]
    [InlineData("Stage7", "> 1", 1)]
    [InlineData("Stage6", ">= 1", 1)]
    [InlineData("Stage6", "> 1 or True", 1)]
    [InlineData("Stage6", "> 2147483648", 1)]
    [InlineData("Stage6", "> 1", 2)]
    public void DistinctSelectionRequiresMatchingGroupSummaryAndExactPredicate(string key, string predicate, int ordinal) {
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED",
            Assert.Throws<ReportException>(() => DistinctSelectionReport(key, predicate, ordinal)).Code);
    }

    [Theory]
    [InlineData(9, 14998, 2)]
    [InlineData(10, 14988, 2)]
    [InlineData(10, 14998, 1)]
    public void LandscapePhysicalPaperRequiresMatchingRulesDriverAndSetup(int setup, int width, int orientation) {
        var definition = DistinctSelectionReport(setup: (byte)setup, width: width, orientation: orientation);
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
    }

    private static ReportDefinition DistinctSelectionReport(string key = "Stage6", string predicate = "> 1", int ordinal = 1,
        byte setup = 10, int width = 14998, int orientation = 2) {
        string[] fields = [GroupField, .. Enumerable.Range(2, 6).Select(i => "Accounts.Stage" + i)];
        var orders = fields.SelectMany((field, i) => Formula($"Group #{i + 1} Order", 5,
            "if IsNull ({" + field + "})\r\nthen 2\r\nelse 2", [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8],
            Reference(field, 0, i), [0, 0, 1, .. new byte[16]])).ToArray();
        var labels = fields.SelectMany((_, i) => Record(0x0079,
            Record(0x0071, [0, 0, 0, 1, 0, 11], Word(41), Dword(1), [0, 0, 0], Word(82)),
            Word(0), [(byte)i, 0, 0, 0, 1, 0])).ToArray();
        var bands = fields.Select((field, i) => (i, StandaloneGroupName($"Group #{i + 1} Name", 4, i),
            NativeHorizontalRuleRecord(15 - i, 100, i == 3 ? width : 14998),
            Group(i + 1, field: field, fieldOrdinal: i, groupLabel: ($"Group #{i + 1} Name", i), orderName: $"@Group #{i + 1} Order")
                .Concat(Record(0x00e6)).ToArray())).ToArray();
        byte[] selection = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(2), Reference("Accounts.Day", 0, 8), Reference(GroupField, 0, 0),
            FormulaSource("{Accounts.Day} >= Date(2022,1,1) and {Accounts.Day} <= Date(2023,12,31) and {" + GroupField + "} <> 'Skip'"),
            [1, 0, 0, 1, .. new byte[7], 1, .. new byte[8]]), new byte[4]);
        byte[] tail = CompactPortraitPageSetup(2);
        tail[13] = 0;
        tail[19] = 1;
        tail[23] = setup;
        byte[] paper = [
            .. Record(0x0066, new byte[3], Dword(720), Dword(720), Dword(720), Dword(720), tail),
            .. Record(0x0005, Word(1)), .. Record(0x0007, Dword(0x11203), Word(orientation), Word(9),
                Word(15), Word(0), Name("crPaperSizeDefault")), .. Record(0x0006),
            .. Record(0x018e, Dword(11899), Dword(16838), UnsetTextReferences(4), Word(1))
        ];
        return ReadGroupCaption(inHeader: true, producerMajor: 14, groupOrder: orders, groupName: labels,
            pageRecords: paper, pageHeaderObject: NativeHorizontalRuleRecord(0, 100, 14998), nestedBands: bands,
            recordSelection: selection, groupSelection: Formula("Group Selection", 2,
                "DistinctCount ({Accounts.Id}, {Accounts." + key + "}) " + predicate,
                dependency: Reference("DistinctCount of Accounts.Id", 2, ordinal), flags: [0, 0, 1, 0, 1, .. new byte[14]]),
            extraProgram: [.. fields.Skip(1).SelectMany(name => Field(name.Substring(9), CrystalSavedFieldType.String)),
                .. Field("Id", CrystalSavedFieldType.Int32), .. Field("Day", CrystalSavedFieldType.Date),
                .. Field("Amount", CrystalSavedFieldType.Number), .. Sort("Accounts.Id", 7),
                .. Enumerable.Range(0, 8).Reverse().SelectMany(level => level == 6
                    ? NativeRecordSummary(9, "Accounts.Id", 7, 4, 4, level)
                    : NativeRecordSummary(0, "Accounts.Amount", 9, 6, 8, level))]);
    }
}
