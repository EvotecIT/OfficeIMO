using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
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
