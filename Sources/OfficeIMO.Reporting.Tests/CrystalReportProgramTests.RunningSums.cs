using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void RunningMaximumUsesNonNullValuesInSelectedOrderWithoutAnImplicitZero() {
        var running = Record(0x0080, Record(0x007e, Record(0x0071, Name("Peak"), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            [4, 0, 0, 0], Reference("Items.Code", 0, 0), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(0), Word(0));
        var input = DeclarativeDefinition(codeType: CrystalSavedFieldType.Number,
            recordSelection: Formula("Record Selection", 1, "{Items.Label} = \"Yes\"", dependency: Reference("Items.Label", 0, 1),
                flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]));
        var program = Compile([.. Record(0x0064, Word(14), new byte[3]), .. input, .. running], promptLength: 16);
        var peak = Assert.Single(program.RunningSums).Expression;
        var item = new ReportTextItem(new ReportRectangle(0, 0, 100, 14), [peak], 10);
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 20), [item], "Records");
        var section = new ReportSection(200, 70, 5, 5, 5, 5, 20, [band]);
        var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, [program.Dataset], [section],
            CultureInfo.InvariantCulture, parameters: program.Parameters);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add(DBNull.Value, "Yes");
        rows.Rows.Add(-2.5d, "Yes");
        rows.Rows.Add(42d, "No");
        rows.Rows.Add(-10d, "Yes");
        rows.Rows.Add(DBNull.Value, "Yes");
        rows.Rows.Add(3d, "Yes");
        var options = new ReportData();
        options.Parameters.Set("LanguageCode", 11d);
        options.Tables["Records"] = rows;
        var result = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(2, result.PageCount);
        Assert.Equal(new object?[] { null, -2.5d, -2.5d, -2.5d, 3d },
            result.Pages.SelectMany(p => p.Items).OfType<PlacedReportText>().Select(text => text.ScalarValue));
        Assert.Throws<ReportException>(() => Compile([.. input, .. running], promptLength: 16));
    }

    [Theory]
    [InlineData(0, "2.00", "6.00")]
    [InlineData(1, "1.00", "2.00")]
    [InlineData(3, "4.24", "3.46")]
    [InlineData(5, "-2.00", "-2.00")]
    [InlineData(6, "2.00", "3.00")]
    [InlineData(9, "2.00", "2.00")]
    public void RunningTotalsUseSelectedKeyChangesAcrossPages(int operation, string afterChange, string final) {
        var running = Record(0x0080, Record(0x007e, Record(0x0071, Name("Activity"), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            [(byte)operation, 0, 0, 0], Reference("Items.Code", 0, 0), Reference(string.Empty, 0, 0xffff), new byte[4]),
            Word(1), Reference("Items.Batch", 0, 2), Word(0));
        var input = DeclarativeDefinition(codeType: operation == 9 ? CrystalSavedFieldType.Int32 : CrystalSavedFieldType.Number,
            extraFields: Field("Batch", CrystalSavedFieldType.Int32),
            recordSelection: Formula("Record Selection", 1, "{Items.Label} = \"Yes\"", dependency: Reference("Items.Label", 0, 1),
                flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]));
        byte[] number = Record(0x00f8, Word(0), [1], Word(0), Word(1), Word(2), [9, 0], Word(0),
            [0], Name(","), Name("."), Name(string.Empty), Word(0), new byte[4], Name("<Default Format>"));
        using var native = BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]), .. input, .. running,
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                detailObject: StandaloneGroupName("#Activity", 9, 0, number), pageHeight: 1900)]);
        var report = CrystalReport.Load(native);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add(-2, "Yes", 1);
        rows.Rows.Add(500, "No", 2);
        rows.Rows.Add(100, "Yes", 1);
        rows.Rows.Add(4, "Yes", 2);
        rows.Rows.Add(4, "Yes", 1);
        var data = new ReportData { Culture = CultureInfo.InvariantCulture, Tables = { ["Records"] = rows } };
        data.Parameters.Set("LanguageCode", 11d);
        var prepared = report.Compile(ReportOutputs.Pdf).Prepare(data);
        string first = operation switch { 3 => "", 6 or 9 => "1.00", _ => "-2.00" };
        foreach (var result in new[] { prepared.Run(), prepared.Run() }) {
            Assert.Equal(2, result.PageCount);
            Assert.Equal(new[] { first, first, afterChange, final },
                result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Select(text => text.Value));
        }
    }

    [Fact]
    public void RunningTotalsCanSupplyTheOnlyQualifiedNamesForTheirInputs() {
        var declarations = DeclarativeDefinition(extraFields: [
            .. Field("Reading", CrystalSavedFieldType.Number), .. Field("Amount", CrystalSavedFieldType.Currency),
            .. Field("OrderId", CrystalSavedFieldType.Int32)]);
        byte[] source = [.. Record(0x0064, Word(14), new byte[3]), .. declarations,
            .. Record(0x0080, Record(0x007e, Record(0x0071, Name("Peak"), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                [4, 0, 0, 0], Reference("Meter.Reading", 0, 2), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(0), Word(0)),
            .. Record(0x0080, Record(0x007e, Record(0x0071, Name("Balance"), [7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                new byte[4], Reference("Invoice.Amount", 0, 3), Reference(string.Empty, 0, 0xffff), new byte[4]),
                Word(1), Reference("Invoice.OrderId", 0, 4), Word(0))];
        using var native = BlankSectionReport(source);
        using var table = CrystalReport.Load(native).CreateDataTable("Records");
        Assert.Equal(typeof(double), table.Columns["Meter.Reading"]!.DataType);
        Assert.Equal(typeof(decimal), table.Columns["Invoice.Amount"]!.DataType);
        Assert.Equal(typeof(int), table.Columns["Invoice.OrderId"]!.DataType);

        var conflict = Calculated("Other order", "{Other.OrderId}", CrystalSavedFieldType.Number, false, true,
            [Reference("Other.OrderId", 0, 4)]);
        var error = Assert.Throws<ReportException>(() => Compile([.. source, .. conflict], promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("consistent qualified reference", error.Message);
    }

    [Fact]
    public void ParameterizedGroupVisibilityDoesNotFilterTabularRowsOrSilentlyPrint() {
        byte[] formulas = [
            .. Calculated("Label", "{Items.Label}", CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)]),
            .. PrintCondition("Section_Visibility", 22,
                "{?LanguageCode} > Count({Items.Code}, {Items.Label}) Or ({?Region} <> '' And {?Region} <> {Items.Label})",
                [Reference("?LanguageCode", 5, 0), Reference("Count of Items.Code", 2, 0), Reference("?Region", 5, 1),
                    Reference("Items.Label", 0, 1)], 1, 3, 9)
        ];
        using var source = BlankSectionReport([.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(extraFormulas: formulas, additionalParameter: TextParameter("Region", 1, false, [], scalarText: true)),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false, conditionalDetail: true)]);
        var definition = CrystalReport.Load(source);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add((short)8, "East");
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.ExcelData);
        Assert.Equal("REPORT_PARAMETER_MISSING", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
        options.Parameters.Set("Region", "North");
        var result = plan.Prepare(options).Run();
        Assert.Equal("East", Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())["Items.Label"]);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Section_Visibility", error.Message);
    }

    [Fact]
    public void CalculatedCrystalRunningSumUsesSelectedDetailOrderAndIndependentRunState() {
        var program = Compile(CalculatedRunningReport(), promptLength: 16);
        var total = Assert.Single(program.RunningSums);
        Assert.Equal(CrystalSavedFieldType.Number, total.Type);
        var items = new[] { total.Expression, program.ComputedFields[7].Expression! }.Select((expression, index) =>
            new ReportTextItem(new ReportRectangle(80 * index, 0, 70, 14), [expression], 10, numberFormat: "F2")).ToArray();
        var details = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 25), items, "Records");
        var section = new ReportSection(200, 64, 5, 5, 5, 5, 25, [details]);
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [program.Dataset], [section],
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
            var options = new ReportData();
            options.Parameters.Set("LanguageCode", 11d);
            options.Tables["Records"] = input;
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
