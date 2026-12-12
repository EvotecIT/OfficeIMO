using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void ProcedureGroupsUseCallerRowsAndFirstPageRecordWithoutQuerying() {
        var report = ProcedureGroups();
        using var rows = report.CreateDataTable("Records");
        var options = new ReportRunOptions();
        options.Parameters.Set("@When", new DateTime(2026, 2, 1, 13, 30, 0));
        options.Parameters.Set("@Id", 12d);
        options.Parameters.Set("Heading", "Register");
        options.Parameters.Set("Left", "West");
        options.Parameters.Set("Right", "East");
        for (int i = 12; i >= 0; i--) rows.Rows.Add(i == 0 ? "A" : "Z", $"Item{i:D2}", i * 1d);
        options.SetData("Records", rows);
        var plan = report.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx);
        var result = plan.Prepare(options).Run();
        using var selected = result.CopyData("Records");
        Assert.Equal(13, selected.Rows.Count);
        Assert.Equal("Item00", selected.Rows[0][1]);
        var labels = result.Pages.Select(page => page.Items.OfType<PlacedReportText>()
            .Select(text => text.Value).ToArray()).ToArray();
        Assert.True(labels.Length > 1);
        for (int i = 0; i < result.Pages.Count; i++) {
            var page = result.Pages[i].Items.OfType<PlacedReportText>().ToArray();
            string first = page.First(item => item.Value.StartsWith("Item", StringComparison.Ordinal)).Value;
            var header = Assert.Single(page, item => item.Rectangle.Top == (i == 0 ? 30 : 10));
            Assert.Equal(first == "Item00" ? "A" : "Z", header.Value);
        }
        Assert.Contains("Register", labels[0]);
        using var file = new MemoryStream();
        result.SaveAsPdf(file);
        string text = OfficeIMO.Pdf.PdfDocument.Load(file.ToArray()).ExtractText();
        for (int i = 0; i <= 12; i++) Assert.Contains($"Item{i:D2}", text);
    }

    [Theory]
    [InlineData("used")]
    [InlineData("label")]
    [InlineData("source")]
    [InlineData("command")]
    [InlineData("operation")]
    public void ProcedureGroupsRejectInconsistentDisplayAndRunningReferences(string damage) =>
        Assert.Throws<ReportException>(() => ProcedureGroups(damage).Compile(ReportOutputs.Pdf));

    private static ReportDefinition ProcedureGroups(string damage = "") {
        byte[] orders = [.. Enumerable.Range(1, 2).SelectMany(level => Formula($"Group #{level} Order", 5,
            "if IsNull ({" + GroupField + "})\r\nthen 2\r\nelse 2", [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8],
            Reference(GroupField, 0, 0), [0, 0, 1, .. new byte[16]]))];
        var labels = Enumerable.Range(0, 2).SelectMany(i => Record(0x79,
            Record(0x71, [0, 0, 0, 1, 0, 11], Word(16), Dword(1), [0, 0, 0], Word(32)),
            Word(0), [(byte)i, 0, 0, 0, 1, 0])).ToArray();
        var bands = Enumerable.Range(0, 2).Select(i => (i,
            StandaloneGroupName($"Group #{i + 1} Name", 4, i), StandaloneGroupName(GroupField, 0, 0),
            Group(i + 1, field: GroupField, fieldOrdinal: 0, groupLabel: ($"Group #{i + 1} Name", i),
                orderName: $"@Group #{i + 1} Order").Concat(Record(0xe6)).ToArray())).ToArray();
        var maximum = Record(0x80, Record(0x7e, Record(0x71, Name("Peak"), [11, 0, 16, 0, 0, 0, 1, 0, 0, 0, 0, 32]),
            [damage == "operation" ? (byte)0 : (byte)4, 0, 0, 0],
            Reference(GroupField, 0, damage == "source" ? 1 : 0), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(0), Word(0));
        return ReadGroupCaption(true, producerMajor: 14, groupOrder: orders, groupName: labels, nestedBands: bands,
            pageHeaderObject: StandaloneGroupName(), procedure: (damage == "label" ? "?Right" : "?Heading",
                StandaloneGroupName("Accounts.Note", 0, 1), damage == "used"
                    ? StandaloneGroupName("#Peak", 9, 0, left: 1650) : StandaloneGroupName("Group #2 Name", 4, 1, left: 1650)),
            extraProgram: [.. Field("Note", CrystalSavedFieldType.Memo), .. Field("Amount", CrystalSavedFieldType.Number),
                .. NativeRecordSummary(0, "Accounts.Amount", 2, 6, 8, 0), .. maximum,
                .. InventoryInput("@When", 0, 15, command: true), .. InventoryInput("@Id", 1, 6, command: damage != "command"),
                .. TextParameter("Heading", 2, false, []), .. TextParameter("Left", 3, false, []), .. TextParameter("Right", 4, false, [])]);
    }
}
