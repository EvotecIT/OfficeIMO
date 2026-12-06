using System.Data;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeBasicPrintCounterAllowsTypedDataAndReportsUnsupportedPrintEvaluation() {
        using var native = BasicPrintCounterReport();
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)8, "Second");
        rows.Rows.Add((short)2, "First");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        var table = Assert.Single(result.Tables);
        Assert.Equal(new[] { "Items.Code", "Items.Label" }, table.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        Assert.Collection(table.Rows.Cast<DataRow>(),
            row => { Assert.Equal((short)2, Assert.IsType<short>(row[0])); Assert.Equal("First", row[1]); },
            row => { Assert.Equal((short)8, Assert.IsType<short>(row[0])); Assert.Equal("Second", row[1]); });

        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Basic global counter", error.Message);
    }

    [Theory]
    [InlineData(true, false, "Report variable binding")]
    [InlineData(false, true, "Basic print counter result")]
    public void NativeBasicPrintCounterRequiresItsDeclaredVariableAndMatchingResult(
        bool wrongDeclaration, bool wrongResult, string diagnostic) {
        using var native = BasicPrintCounterReport(wrongDeclaration, wrongResult);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
    }

    [Fact]
    public void NativeBasicPrintCounterCannotBeUsedAsADataFormulaOperand() {
        using var native = BasicPrintCounterReport(useAsDataOperand: true);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Equal("Derived amount", failure.Location);
        Assert.Contains("Unresolved declarative calculated field", failure.Message);
    }

    private static MemoryStream BasicPrintCounterReport(bool wrongDeclaration = false, bool wrongResult = false,
        bool useAsDataOperand = false) {
        byte[] Counter(string name, string assignment, string result) => Calculated(name,
            $"WhilePrintingRecords\r\nGlobal BatchPosition As Number\r\n{assignment}\r\nFormula = {result}",
            CrystalSavedFieldType.Number, false, false, [], printCounter: true, basicSyntax: true);
        byte[] counters = [
            .. Counter("Item position", "BatchPosition = BatchPosition + 1", wrongResult ? "OtherPosition" : "BatchPosition"),
            .. Counter("Clear position", "BatchPosition = 0", "batchposition"),
            .. useAsDataOperand ? Calculated("Derived amount", "{@Item position}", CrystalSavedFieldType.Number,
                false, true, [Reference("@Item position", 1, 7)]) : []
        ];
        return BlankSectionReport([.. Record(0x0064, Word(11), new byte[5], Name("Numbered list")),
            .. DeclarativeDefinition(extraFormulas: counters, additionalVariables: [wrongDeclaration ? "Unrelated" : "BatchPosition"],
                includeSavedDataSelection: false),
            .. Sort("Items.Code", 0), .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                displayedDetail: ("@Item position", 7, true, null))]);
    }
}
