using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void UnusedNativeSqlExpressionDeclarationsLeaveApplicationDataAndGroupOutputIntact() {
        var report = ReadGroupCaption(inHeader: true, extraProgram: [
            .. Field("Amount", CrystalSavedFieldType.Currency), .. CurrencySummary("Accounts.Amount", 1, inGroup: true),
            .. SqlExpressionDeclaration("Projected amount", "`Accounts`.`Amount`"),
            .. SqlExpressionDeclaration("Unused placeholder", "", emptyString: true)
        ]);
        using var rows = new DataTable();
        rows.Columns.Add("Accounts.Region", typeof(string));
        rows.Columns.Add("Accounts.Amount", typeof(decimal));
        rows.Rows.Add("North", 70.50m);
        rows.Rows.Add("North", 22.25m);
        var result = report.Compile(ReportOutputs.TabularXlsx | ReportOutputs.Pdf).Prepare(new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }
        }).Run();

        var records = result.EvaluatedRecords["Records"];
        Assert.Equal(new[] { "Accounts.Region", "Accounts.Amount" }, records.Table.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        Assert.Equal(new[] { 70.50m, 22.25m }, records.Table.Rows.Cast<DataRow>().Select(row => Assert.IsType<decimal>(row[1])));
        Assert.Equal(92.75m, Assert.IsType<decimal>(Assert.Single(records.Groups).Summaries[0]));
        Assert.Equal("Totals for North:\t", Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    [Theory]
    [InlineData("`Accounts`.`Amount` + 5", 0, "SQL expression projection")]
    [InlineData("`Accounts`.`Other`", 0, "SQL expression projection")]
    [InlineData("`Accounts`.`Amount`", 1, "SQL expression dependencies")]
    public void NativeSqlExpressionDeclarationRejectsUnqualifiedSources(string expression, int dependencies, string message) {
        var issue = Assert.Throws<ReportException>(() => ReadGroupCaption(inHeader: true, extraProgram: [
            .. Field("Amount", CrystalSavedFieldType.Currency), .. CurrencySummary("Accounts.Amount", 1, inGroup: true),
            .. SqlExpressionDeclaration("Projected amount", expression, dependencies: dependencies)
        ]));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
        Assert.Contains(message, issue.Message);
    }

    [Fact]
    public void NativeSqlExpressionDeclarationRejectsAnAmbiguousDottedTableName() {
        var issue = Assert.Throws<ReportException>(() => ReadGroupCaption(inHeader: true, extraProgram: [
            .. Field("Totals.Amount", CrystalSavedFieldType.Currency), .. CurrencySummary("Accounts.Totals.Amount", 1, inGroup: true),
            .. SqlExpressionDeclaration("Projected amount", "`Accounts.Totals`.`Amount`")
        ]));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", issue.Code);
        Assert.Contains("SQL expression projection", issue.Message);
    }

    private static byte[] SqlExpressionDeclaration(string name, string expression, bool emptyString = false, int dependencies = 0) =>
        Record(0x0081, Record(0x0071, Name(name), emptyString
            ? [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]
            : [7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]), Name(expression), Word(0), Word(dependencies),
            dependencies == 0 ? [] : Reference("Accounts.Amount", 0, 1));
}
