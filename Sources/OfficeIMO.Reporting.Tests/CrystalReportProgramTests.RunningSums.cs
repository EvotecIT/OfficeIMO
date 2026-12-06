using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CalculatedCrystalRunningSumUsesSelectedDetailOrderAndIndependentRunState() {
        var program = Compile(CalculatedRunningReport(), promptLength: 16);
        var total = Assert.Single(program.RunningSums);
        Assert.Equal(CrystalSavedFieldType.Number, total.Type);
        var items = new[] { total.Expression, program.ComputedFields[7].Expression! }.Select((expression, index) =>
            new ReportTextItem(new ReportRectangle(80 * index, 0, 70, 14), [expression], 10, numberFormat: "F2")).ToArray();
        var details = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 25), items, "Records");
        var section = new ReportSection(200, 64, 5, 5, 5, 5, 25, [details]);
        var definition = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [program.Dataset], [section],
            CultureInfo.InvariantCulture, parameters: program.Parameters);
        var plan = definition.Compile(ReportOutputs.Pdf);
        using var rows = new DataTable();
        foreach (var field in program.Dataset.FieldTypes!) rows.Columns.Add(field.Key, field.Value);
        rows.Rows.Add(DBNull.Value, "Use", 0d, 100d);
        rows.Rows.Add(500d, "Ignore", 1d, 100d);
        rows.Rows.Add(9d, "Use", 1.75d, 100d);
        rows.Rows.Add(20d, "Use", DBNull.Value, 100d);
        rows.Rows.Add(1d, "Use", 2.5d, 100d);

        var first = Prepare(rows).Run();
        Assert.Equal(2, first.PageCount);
        Assert.Equal(new object?[] { null, null, 7.25d, 107.25d, 7.25d, 107.25d, 5.75d, 105.75d }, Values(first));

        using var second = rows.Clone();
        second.Rows.Add(3d, "Use", 1d, 5d);
        var reusable = Prepare(second);
        Assert.Equal(new object?[] { 2d, 7d }, Values(reusable.Run()));
        Assert.Equal(new object?[] { 2d, 7d }, Values(reusable.Run()));

        using var overflowing = rows.Clone();
        overflowing.Rows.Add(double.MaxValue, "Use", 0d, 0d);
        overflowing.Rows.Add(double.MaxValue, "Use", 0d, 0d);
        var failure = Assert.Throws<ReportException>(() => Prepare(overflowing).Run());
        Assert.Equal("REPORT_RUNNING_SUM_RANGE", failure.Code);
        Assert.Equal("#RTotal0", failure.Location);

        PreparedReport Prepare(DataTable input) {
            var options = new ReportRunOptions();
            options.Parameters.Set("LanguageCode", 11d);
            options.Data.Add("Records", input);
            return plan.Prepare(options);
        }

        static object?[] Values(ReportResult result) => result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
            .Select(text => text.ScalarValue).ToArray();
    }

    [Fact]
    public void CrystalRejectsARunningSumThatReadsItsOwnBalanceThroughAFormula() {
        var failure = Assert.Throws<ReportException>(() => Compile(CalculatedRunningReport(cycle: true), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("Cyclic or deep formula dependency", failure.Message);
    }

    [Fact]
    public void CrystalCountsTheRunningInputTowardTheConsumingFormulaDepth() {
        var supported = Compile(CalculatedRunningReport(movementAliases: 60), promptLength: 16);
        Assert.NotNull(supported.ComputedFields[7].Expression);
        var failure = Assert.Throws<ReportException>(() => Compile(CalculatedRunningReport(movementAliases: 61), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("evaluation depth limit", failure.Message);
    }

    [Fact]
    public void CrystalNullCheckRejectsABoundRunningTotal() {
        var failure = Assert.Throws<ReportException>(() => Compile(
            CalculatedRunningReport(balanceFormula: "If IsNull({#RTotal0}) Then {@Opening} Else {#RTotal0}"), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("bound database field", failure.Message);
    }

    private static byte[] CalculatedRunningReport(bool cycle = false, int movementAliases = 0, string balanceFormula = "{@Opening} + {#RTotal0}") {
        byte[] balance = Calculated("Balance", balanceFormula, CrystalSavedFieldType.Number, false, true,
            [Reference("@Opening", 1, 9), Reference("#RTotal0", 9, 0)], fieldEvaluation: true, runningSum: true);
        byte[] movement = cycle
            ? Calculated("Movement", "{@Balance}", CrystalSavedFieldType.Number, false, true, [Reference("@Balance", 1, 7)])
            : Calculated("Movement", "{Items.Code} - {Items.Credit}", CrystalSavedFieldType.Number, false, true,
                [Reference("Items.Code", 0, 0), Reference("Items.Credit", 0, 2)]);
        // A separate alias still gives the pushed reader the original Credit field identity in the cyclic variant.
        byte[] credit = Calculated("Credit", "{Items.Credit}", CrystalSavedFieldType.Number, false, true, [Reference("Items.Credit", 0, 2)]);
        byte[] opening = Calculated("Opening", "{Items.Open}", CrystalSavedFieldType.Number, false, true, [Reference("Items.Open", 0, 3)]);
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Use\"",
            dependency: Reference("Items.Label", 0, 1), flags: flags);
        string movementName = "Movement";
        int movementSlot = 8;
        var aliases = new List<byte>();
        for (int index = 0; index < movementAliases; index++) {
            string alias = "MovementAlias" + index.ToString(CultureInfo.InvariantCulture);
            aliases.AddRange(Calculated(alias, "{@" + movementName + "}", CrystalSavedFieldType.Number,
                false, true, [Reference("@" + movementName, 1, movementSlot)]));
            movementName = alias;
            movementSlot = 11 + index;
        }
        byte[] layout = DeclarativeDefinition(extraFormulas: [.. balance, .. movement, .. opening, .. credit, .. aliases],
            codeType: CrystalSavedFieldType.Number, extraFields: [.. Field("Credit", CrystalSavedFieldType.Number), .. Field("Open", CrystalSavedFieldType.Number)],
            recordSelection: selection);
        byte[] total = Record(0x0080, Record(0x007e, Record(0x0071, Name("RTotal0"), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            new byte[4], Reference("@" + movementName, 1, movementSlot), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(0), Word(0));
        return [.. layout, .. total];
    }
}
