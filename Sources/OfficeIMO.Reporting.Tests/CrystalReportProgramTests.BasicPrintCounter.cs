using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeBasicPrintCounterFollowsSortedRowsAndRestartsForEachRun(bool accumulate) {
        using var native = BasicPrintCounterReport(accumulate: accumulate);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)8, "Second");
        rows.Rows.Add((short)2, "First");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        var table = Assert.Single(result.Tables);
        Assert.Equal(new[] { "Items.Code", "Items.Label" }, table.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        Assert.Collection(table.Rows.Cast<DataRow>(),
            row => { Assert.Equal((short)2, Assert.IsType<short>(row[0])); Assert.Equal("First", row[1]); },
            row => { Assert.Equal((short)8, Assert.IsType<short>(row[0])); Assert.Equal("Second", row[1]); });

        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options);
        for (int run = 0; run < 2; run++) {
            var counters = prepared.Run().Pages.SelectMany(page => page.Items)
                .OfType<PlacedReportText>().Select(item => item.ScalarValue);
            if (accumulate) Assert.Equal(new[] { 13d, 32d }, counters.OfType<double>());
            else Assert.Equal(new[] { 1, 2 }, counters.OfType<int>());
        }
    }

    [Theory]
    [InlineData(true, false, "Report variable binding")]
    [InlineData(false, true, "Basic print counter result")]
    public void NativeBasicPrintCounterRequiresItsDeclaredVariableAndMatchingResult(
        bool wrongDeclaration, bool wrongResult, string diagnostic) {
        using var native = BasicPrintCounterReport(wrongDeclaration, wrongResult);
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
    }

    [Fact]
    public void NativeBasicPrintCounterCannotBeUsedAsADataFormulaOperand() {
        using var native = BasicPrintCounterReport(useAsDataOperand: true);
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Equal("Derived amount", failure.Location);
        Assert.Contains("Unresolved declarative calculated field", failure.Message);
    }

    private static MemoryStream BasicPrintCounterReport(bool wrongDeclaration = false, bool wrongResult = false,
        bool useAsDataOperand = false, bool accumulate = false) {
        byte[] Counter(string name, string assignment, string result, bool readsCode = false) => Calculated(name,
            $"WhilePrintingRecords\r\nGlobal BatchPosition As Number\r\n{assignment}\r\nFormula = {result}",
            CrystalSavedFieldType.Number, false, readsCode, readsCode ? [Reference("Items.Code", 0, 0), Reference("?LanguageCode", 5, 0)] : [],
            printCounter: true, basicSyntax: true);
        byte[] counters = [
            .. Counter("Item position", "BatchPosition = BatchPosition + " + (accumulate ? "{Items.Code} + {?LanguageCode}" : "1"),
                wrongResult ? "OtherPosition" : "BatchPosition", accumulate),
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
