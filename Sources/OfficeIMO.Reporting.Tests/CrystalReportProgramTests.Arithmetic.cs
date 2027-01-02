using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CurrencyAliasesQuotientsAndMixedBranchesPreserveCheckedNumberValues() {
        var price = Reference("Items.Price", 0, 2);
        byte[] formulas = [
            .. Calculated("Quoted", "{Items.Price}", CrystalSavedFieldType.Number, false, true, [price]),
            .. Calculated("Each", "{Items.Price} / 10", CrystalSavedFieldType.Number, false, true, [price]),
            .. Calculated("Override", "If {Items.Label} = 'X' Then 2.5 Else {Items.Price}", CrystalSavedFieldType.Number,
                false, true, [Reference("Items.Label", 0, 1), price])
        ];
        var program = Compile(DeclarativeDefinition(extraFormulas: formulas,
            extraFields: Field("Price", CrystalSavedFieldType.Currency)), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Price", typeof(decimal));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        object? Evaluate(int slot, object value, string label = "A") =>
            program.ComputedFields[slot].Expression!.Evaluate(scope.WithRecord(rows.Rows.Add(label, value)), default);

        Assert.Equal(12.3456d, Evaluate(7, 12.3456m));
        Assert.Equal(-1.25d, Evaluate(8, -12.5m));
        Assert.Equal(12.3456d, Evaluate(9, 12.3456m));
        Assert.Equal(2.5d, Evaluate(9, DBNull.Value, "X"));
        foreach (int slot in new[] { 7, 8, 9 }) {
            Assert.Null(Evaluate(slot, DBNull.Value));
            Assert.Equal("CRYSTAL_FORMULA_RANGE",
                Assert.Throws<ReportException>(() => Evaluate(slot, 922337203685477.5807m)).Code);
        }
    }

    [Fact]
    public void CurrencyThresholdUsesTheTypedDefaultAndRejectsAnInexactNumberResult() {
        var formula = Calculated("Premium", "If {Items.Price} > 50 Then {Items.Price}",
            CrystalSavedFieldType.Number, false, true, [Reference("Items.Price", 0, 2)]);
        var program = Compile(DeclarativeDefinition(extraFormulas: formula, codeType: CrystalSavedFieldType.Int32,
            extraFields: Field("Price", CrystalSavedFieldType.Currency)), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Price", typeof(decimal));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        object? Evaluate(decimal price) => program.ComputedFields[7].Expression!.Evaluate(scope.WithRecord(rows.Rows.Add(price)), default);
        Assert.Equal(0d, Evaluate(50m));
        Assert.Equal(50.0001d, Evaluate(50.0001m));
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => Evaluate(50.00001m)).Code);
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => Evaluate(decimal.MinValue)).Code);
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => Evaluate(922337203685477.5807m)).Code);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CurrencyRoundsEachAdditionFromTheFirstCurrencyOperand(bool basic) {
        string prefix = basic ? "Dim charge As Currency\ncharge = {Items.Code}\nFormula = "
            : "Local CurrencyVar charge := {Items.Code}; ";
        var source = prefix + "ToText(0.00006 + 0.00006 + charge, 4) & \"/\" & ToText(charge + 0.00006 + 0.00006, 4)";
        using var native = BasicCalculatedFieldReport(source, basic);
        var report = CrystalReport.LoadReport(native, [], useSavedData: false, 200).Definition;
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add((short)1, "Sample");
        var data = new ReportData(rows) { Culture = CultureInfo.InvariantCulture };
        data.Parameters.Set("LanguageCode", 11d);
        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData, OfficeLossPolicy.Fail).Prepare(data).Run();
        var text = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>());
        Assert.Equal("1.0001/1.0002!", text.Value);
    }

    [Fact]
    public void CurrencyProductsAndSumsPreserveFourPlacesAndPropagateMissingRows() {
        var formula = Calculated("Subtotal", "{Items.Code} * {Items.Price} - {Items.Discount}",
            CrystalSavedFieldType.Currency, false, true,
            [Reference("Items.Code", 0, 0), Reference("Items.Price", 0, 2), Reference("Items.Discount", 0, 3)]);
        var fields = new byte[][] { Field("Price", CrystalSavedFieldType.Currency), Field("Discount", CrystalSavedFieldType.Currency) };
        var program = Compile(DeclarativeDefinition(extraFormulas: formula, codeType: CrystalSavedFieldType.Int32,
            extraFields: fields.SelectMany(field => field).ToArray()), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Price", typeof(decimal));
        rows.Columns.Add("Items.Discount", typeof(decimal));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        object? Evaluate(DataRow row) => program.ComputedFields[7].Expression!.Evaluate(scope.WithRecord(row), default);
        Assert.Equal(2702159776422.3002m, Evaluate(rows.Rows.Add(3, 900719925474.1001m, .0001m)));
        Assert.Null(Evaluate(rows.Rows.Add(2, DBNull.Value, .01m)));
        const decimal maximum = 922337203685477.5807m;
        Assert.Equal(maximum, Evaluate(rows.Rows.Add(1, maximum, 0m)));
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => Evaluate(rows.Rows.Add(1, maximum, -.0001m))).Code);
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => Evaluate(rows.Rows.Add(2, maximum, maximum))).Code);
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => Evaluate(rows.Rows.Add(2, decimal.MaxValue, 0m))).Code);
    }

    [Fact]
    public void CurrencyConditionalsFeedBoundArithmeticWithoutLosingOrderOrNulls() {
        byte[] formulas = [
            .. Calculated("Billed amount", "If ({Items.Label} = {Items.Currency} Or {Items.Label} = '##') Then {Items.Code} Else {Items.Foreign}",
                CrystalSavedFieldType.Number, false, true,
                [Reference("Items.Label", 0, 1), Reference("Items.Currency", 0, 2), Reference("Items.Code", 0, 0), Reference("Items.Foreign", 0, 3)]),
            .. Calculated("Balance", "{@Billed amount} - {Items.Credit} + .125", CrystalSavedFieldType.Number, true, true,
                [Reference("@Billed amount", 1, 7), Reference("Items.Credit", 0, 4)]),
            .. Calculated("Intermediate overflow", "{Items.Code} + {Items.Credit} - {Items.Credit}", CrystalSavedFieldType.Number, false, true,
                [Reference("Items.Code", 0, 0), Reference("Items.Credit", 0, 4)])
        ];
        byte[] fields = [.. Field("Currency", CrystalSavedFieldType.String), .. Field("Foreign", CrystalSavedFieldType.Number),
            .. Field("Credit", CrystalSavedFieldType.Number)];
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formulas, codeType: CrystalSavedFieldType.Number, extraFields: fields), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Currency", typeof(string));
        rows.Columns.Add("Items.Foreign", typeof(double));
        rows.Columns.Add("Items.Credit", typeof(double));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);

        Assert.Equal(12.375d, Evaluate(8, rows.Rows.Add(15.75d, "EUR", "EUR", DBNull.Value, 3.5d)));
        Assert.Equal(12.375d, Evaluate(8, rows.Rows.Add(15.75d, "##", "EUR", DBNull.Value, 3.5d)));
        Assert.Equal(-6.25d, Evaluate(8, rows.Rows.Add(DBNull.Value, "USD", "EUR", 3.125d, 9.5d)));
        Assert.Null(Evaluate(8, rows.Rows.Add(15.75d, "##", DBNull.Value, 4.5d, 3.5d)));
        Assert.Null(Evaluate(8, rows.Rows.Add(15.75d, "EUR", "EUR", 4.5d, DBNull.Value)));
        var tooLarge = rows.Rows.Add(double.MaxValue, "EUR", "EUR", 0d, double.MaxValue);
        var error = Assert.Throws<ReportException>(() => Evaluate(9, tooLarge));
        Assert.Equal("CRYSTAL_FORMULA_RANGE", error.Code);
        Assert.Equal("Intermediate overflow", error.Location);

        object? Evaluate(int slot, DataRow row) => compiled.ComputedFields[slot].Expression!.Evaluate(scope.Child(null, [row]), default);
    }

    [Fact]
    public void CrystalAndBindsBeforeOrAndSkipsOnlyUnneededPredicates() {
        byte[][] references = [Reference("Items.Label", 0, 1), Reference("Items.Code", 0, 0)];
        byte[] formulas = [
            .. Calculated("Unparenthesized", "If {Items.Label} = 'A' Or {Items.Label} = 'B' And {Items.Code} > 0 Then 1 Else 2",
                CrystalSavedFieldType.Number, false, true, references),
            .. Calculated("Grouped", "If ({Items.Label} = 'A' Or {Items.Label} = 'B') And {Items.Code} > 0 Then 1 Else 2",
                CrystalSavedFieldType.Number, false, true, references)
        ];
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formulas, codeType: CrystalSavedFieldType.Number), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Code", typeof(double));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);

        var first = scope.Child(null, [rows.Rows.Add("A", DBNull.Value)]);
        var second = scope.Child(null, [rows.Rows.Add("B", 3d)]);
        var other = scope.Child(null, [rows.Rows.Add("C", DBNull.Value)]);
        Assert.Equal(1d, compiled.ComputedFields[7].Expression!.Evaluate(first, default));
        Assert.Null(compiled.ComputedFields[8].Expression!.Evaluate(first, default));
        Assert.Equal(1d, compiled.ComputedFields[7].Expression!.Evaluate(second, default));
        Assert.Equal(2d, compiled.ComputedFields[7].Expression!.Evaluate(other, default));
    }

    [Fact]
    public void CrystalSubtractionRejectsTextOperands() {
        var formula = Calculated("Invalid subtraction", "{Items.Label} - 'A'", CrystalSavedFieldType.String, false, true,
            [Reference("Items.Label", 0, 1)]);
        var failure = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("subtraction requires Number operands", failure.Message);
    }

    private static byte[] Field(string name, CrystalSavedFieldType type) =>
        Record(0x0073, Record(0x0072, Record(0x0071, Name(name), [(byte)type])));
}
