using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData("Default: 'Fallback';", "Fallback!")]
    [InlineData(";", "!")]
    public void CrystalSelectPrintsFirstMatchingCaseOrTypedDefault(string suffix, string unmatched) {
        string expression = "Select {Items.Code} Case 17, 19: 'Pair' Case 19 To 24: 'Range' Case 0: 'Zero' " + suffix;
        using var native = BasicCalculatedFieldReport(expression, basicSyntax: false);
        var definition = CrystalReportImport.Load(native);
        using var table = definition.CreateDataTable("Records");
        foreach (short code in new short[] { 19, 20, 24, 0, 25 }) {
            var row = table.NewRow();
            row["Items.Code"] = code;
            row["Items.Label"] = "Source";
            table.Rows.Add(row);
        }
        var options = new ReportRunOptions();
        options.SetData("Records", table);
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(new[] { "Pair!", "Range!", "Range!", "Zero!", unmatched },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));
    }

    [Theory]
    [InlineData("Select {Items.Code} Case 1: 'Text' Default: 2;")]
    [InlineData("Select {Items.Code} Case 'One': 'Text';")]
    [InlineData("Select {Items.Code} Case 1: 'Text'; 'After'")]
    public void CrystalSelectRejectsMixedTypesAndTrailingStatements(string expression) {
        using var native = BasicCalculatedFieldReport(expression, basicSyntax: false);
        var error = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
    }

    [Fact]
    public void CurrencyCanBeComparedToWholeNumbersLargerThanInt32() {
        byte[] fields = Field("Amount", CrystalSavedFieldType.Currency);
        var formula = Calculated("Band", "If {Items.Amount} > Truncate(3000000000) Then \"High\" Else \"Low\"",
            CrystalSavedFieldType.String, false, true, [Reference("Items.Amount", 0, 2)]);
        var program = Compile(DeclarativeDefinition(extraFields: fields, extraFormulas: formula), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Amount", typeof(decimal));
        var parent = ReportScope.Root(new Dictionary<string, DataTable>(), System.Globalization.CultureInfo.InvariantCulture, 1000);
        Assert.Equal("High", program.ComputedFields[7].Expression!.Evaluate(parent.Child(null, [rows.Rows.Add(3000000000.0001m)]), default));
    }

    [Fact]
    public void BasicSelectKeepsExactCurrencyComparisonsAndChecksTheRange() {
        const string expression = """
            Select Case {Items.Amount}
                Case {Items.Low} To {Items.High}
                    Formula = "Inside"
                Case Else
                    Formula = "Outside"
            End Select
            """;
        byte[] fields = [.. Field("Amount", CrystalSavedFieldType.Currency), .. Field("Low", CrystalSavedFieldType.Currency),
            .. Field("High", CrystalSavedFieldType.Currency)];
        var formula = Calculated("Band", expression, CrystalSavedFieldType.String, false, true,
            [Reference("Items.Amount", 0, 2), Reference("Items.Low", 0, 3), Reference("Items.High", 0, 4)], basicSyntax: true);
        var program = Compile(DeclarativeDefinition(extraFields: fields, extraFormulas: formula), promptLength: 16);
        using var rows = new DataTable();
        foreach (string column in new[] { "Items.Amount", "Items.Low", "Items.High" }) rows.Columns.Add(column, typeof(decimal));
        var parent = ReportScope.Root(new Dictionary<string, DataTable>(), System.Globalization.CultureInfo.InvariantCulture, 1000);
        object? Evaluate(decimal amount, decimal high) => program.ComputedFields[7].Expression!.Evaluate(
            parent.Child(null, [rows.Rows.Add(amount, 1.01m, high)]), default);
        Assert.Equal("Inside", Evaluate(1.02m, 1.02m));
        Assert.Equal("Outside", Evaluate(1.03m, 1.02m));
        Assert.Throws<ReportException>(() => Evaluate(1.02m, decimal.MaxValue));
    }

    [Fact]
    public void UnboundDateTimePlaceholderReservesItsSlotButCannotSupplyADate() {
        var orphan = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Old date"), [15], Word(255), Dword(1), [0], Dword(0x1fffe)),
            Word(0), FormulaSource("{Items.Removed}"), [0], new byte[19]), new byte[4]);
        var program = Compile(DeclarativeDefinition(extraFormulas: orphan), promptLength: 16);
        Assert.Null(program.ComputedFields[7].Expression);
        var dependent = Calculated("Restored date", "{@Old date}", CrystalSavedFieldType.DateTime,
            false, true, [Reference("@Old date", 1, 7)]);
        var error = Assert.Throws<ReportException>(() => Compile(
            DeclarativeDefinition(extraFormulas: [.. orphan, .. dependent]), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
    }
}
