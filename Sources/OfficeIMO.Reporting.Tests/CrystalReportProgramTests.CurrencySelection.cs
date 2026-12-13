using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string SelectedRegions = "{Accounts.Region} in [\"East\", \"O'Brien\", \"North\"] and {Accounts.Price} >= $10.0001";
    private const string SelectedTotals = "Sum ({Accounts.Price}, {Accounts.Region}) >= $30.0001";

    [Theory]
    [InlineData(true, false)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(false, true)]
    public void XiSelectionPreservesTheCorrectCurrencyDenominator(bool byGroup, bool sorted) {
        byte[] source = XiSelectionData(byGroup ? SelectedTotals : SelectedRegions, byGroup);
        if (sorted) source = [.. source, .. Sort("Accounts.Price", 1)];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(source))
        ]));
        var definition = CrystalReportImport.Load(native);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("East", 20m);
        rows.Rows.Add("East", 10m);
        rows.Rows.Add("North", 10.0001m);
        rows.Rows.Add("North", 20m);
        rows.Rows.Add("West", 20m);
        rows.Rows.Add("East", DBNull.Value);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var run = definition.Compile(ReportOutputs.DataXml | ReportOutputs.TabularXlsx).Prepare(options).Run();
        using var selected = run.CopyData("Records");
        Assert.Equal(byGroup ? new[] { "North", "North" } : new[] { "East", "North", "North" },
            selected.Rows.Cast<DataRow>().Select(row => (string)row[0]));
        using var xml = new MemoryStream();
        run.SaveAsDataXml(xml);
        xml.Position = 0;
        var dataset = XDocument.Load(xml).Descendants("Dataset").Single();
        decimal total = byGroup ? 80.0001m : 50.0001m;
        Assert.Equal(total, (decimal)dataset.Element("Summaries")!.Elements("Summary").Single());
        var north = dataset.Descendants("Group").Single(group => (string?)group.Attribute("key") == "North");
        var amounts = north.Element("Summaries")!.Elements("Summary").ToArray();
        Assert.Equal(30.0001m, (decimal)amounts[0]);
        Assert.Equal(100 * 30.0001 / (double)total, (double)amounts[1], 9);
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
    }

    [Fact]
    public void XiGroupSelectionPreservesTheSortedGrandTotalWhenEveryGroupIsHidden() {
        byte[] source = [.. XiSelectionData(SelectedTotals, true), .. Sort("Accounts.Price", 1)];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(source))
        ]));
        var definition = CrystalReportImport.Load(native);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("East", 22m);
        rows.Rows.Add("North", 15m);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var run = definition.Compile(ReportOutputs.DataXml).Prepare(options).Run();
        using var xml = new MemoryStream();
        run.SaveAsDataXml(xml);
        xml.Position = 0;
        var dataset = XDocument.Load(xml).Descendants("Dataset").Single();
        Assert.Empty(dataset.Descendants("Group"));
        Assert.Equal(37m, (decimal)dataset.Element("Summaries")!.Elements("Summary").Single());
    }

    [Theory]
    [InlineData("0.00001", "REPORT_SUM_RANGE")]
    [InlineData("922337203685477.5808", "REPORT_SUM_RANGE")]
    [InlineData("922337203685477.5807", "REPORT_SUM_RANGE")]
    public void XiGroupSelectionRejectsInvalidAmountsAndOverflowBeforeFiltering(string amount, string code) {
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(XiSelectionData(SelectedTotals, true)))
        ]));
        var definition = CrystalReportImport.Load(native);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("East", decimal.Parse(amount, System.Globalization.CultureInfo.InvariantCulture));
        rows.Rows.Add("East", 1m);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        Assert.Equal(code, Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.TabularXlsx)
            .Prepare(options).Run()).Code);
    }

    [Theory]
    [InlineData(SelectedRegions + " or true", false)]
    [InlineData("{Accounts.Region} in [3] and {Accounts.Price} >= $10", false)]
    [InlineData("{Accounts.Region} in ['East'] and {Accounts.Price} >= $0.00001", false)]
    [InlineData("Sum ({Accounts.Price}, {Accounts.Unknown}) >= $10", true)]
    [InlineData(SelectedTotals + " and false", true)]
    public void XiSelectionRejectsUnresolvedOrTrailingTerms(string source, bool byGroup) =>
        Assert.Throws<ReportException>(() => Compile(XiSelectionData(source, byGroup)));

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void XiSelectionRequiresTheDeclaredGroupSum(int ordinal) =>
        Assert.Throws<ReportException>(() => Compile(XiSelectionData(SelectedTotals, true, ordinal)));

    private static byte[] XiSelectionData(string expression, bool byGroup, int ordinal = 0) {
        byte[] selection = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(2), Reference(GroupField, 0, 0), Reference("Accounts.Price", 0, 1), FormulaSource(expression),
            [1, 0, 0, 1, .. new byte[7], 1, .. new byte[8]]), new byte[4]);
        byte[] settings = Record(0x0160, [0, 1, 1, 0, 0, 0, 1, 0, 1, 0, 1, 0, 1, 0, 0, 0, 1, .. new byte[7], 1, .. new byte[11], 1, 0, 1]);
        return [
            .. Definition(Record(0x0064, Word(11), new byte[3]), groupLayout: [], reportOptions: settings,
                recordSelection: byGroup ? null : selection,
                groupSelection: byGroup ? Formula("Group Selection", 2, expression, dependency: Reference("Sum of Accounts.Price", 2, ordinal),
                    flags: [0, 0, 1, 0, 1, .. new byte[14]]) : null),
            .. Field("Price", CrystalSavedFieldType.Currency),
            .. NativeRecordSummary(0, "Accounts.Price", 1, 7, 8, 1),
            .. NativeRecordSummary(0, "Accounts.Price", 1, 7, 8, 0),
            .. Record(0x007f, Record(0x007e, Record(0x0071, Dword(1), Word(6), Word(8), Dword(1), [0], Dword(8)),
                new byte[4], Reference("Accounts.Price", 0, 1), Reference(string.Empty, 0, 0xffff),
                [0, 1, 0, 0, 0, 0]), Word(1), Word(1)),
            .. Group(1, compact: true, topMode: 0), .. Record(0x00e6)
        ];
    }
}
