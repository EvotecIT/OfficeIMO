using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("TAKE({10;20;30}+1,2)", 11d, 21d)]
    [InlineData("TOCOL({1,2}+1)", 2d, 3d)]
    [InlineData("DROP(SEQUENCE(3)*2,1)", 4d, 6d)]
    public void FormulaEvaluator_ReshapesNestedArrayArithmetic(string formula, double first, double second) {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        sheet.SetDynamicArrayFormula("A1", formula);

        workbook.Calculate();

        Assert.Equal(first, sheet.Cell("A1").GetValue().Value);
        Assert.Equal(second, sheet.Cell("A2").GetValue().Value);
    }

    [Fact]
    public void FormulaEvaluator_SpillWaitsForAPrecedentWhoseSpillIsStillBeingPlanned() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        sheet.SetDynamicArrayFormula("A1", "SEQUENCE(1,1,C3)");
        sheet.SetDynamicArrayFormula("B2", "SEQUENCE(2,2,1+D4)");

        workbook.Calculate();

        Assert.Equal(4d, sheet.Cell("A1").GetValue<double>());
        Assert.Equal(4d, sheet.Cell("C3").GetValue<double>());
        Assert.Null(sheet.Cell("D4").GetValue().Value);
    }

    [Fact]
    public void FormulaEvaluator_UnresolvedSpillOwnershipDoesNotCacheAReaderOfAPotentialChildAsBlank() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        sheet.Cell("A1").Formula("A3+10");
        sheet.SetDynamicArrayFormula("A2", "SEQUENCE(2,1,1+B5)");
        sheet.SetDynamicArrayFormula("A4", "SEQUENCE(2,A3-1)");

        workbook.Calculate();

        Assert.True(!sheet.TryGetCachedFormulaValue(1, 1, out string? result) || result == "12",
            $"A1 cached {result} before its spill dependency was resolved.");
    }

    [Fact]
    public void FormulaEvaluator_TrimRangeUsesLexicalBindingsAndPlannedSpillChildren() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        workbook.SetNamedFormula("grid", "Data!$A$1:$A$2", save: false);
        sheet.SetDynamicArrayFormula("A2", "SEQUENCE(3)");
        sheet.Cell("B1").Formula("ROWS(TRIMRANGE(A:A))");
        sheet.Cell("C1").Formula("LET(grid,{1;2},SUM(TRIMRANGE(grid)))");

        workbook.Calculate();

        Assert.Equal(3d, sheet.Cell("B1").GetValue().Value);
        Assert.Equal(3d, sheet.Cell("C1").GetValue().Value);
    }

    [Fact]
    public void FormulaEvaluator_RegexLookupLeavesUnresolvedReturnValuesUnevaluated() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        sheet.Cell("A1").Value("a");
        sheet.Cell("A2").Value("b");
        sheet.Cell("B1").Formula("UNREGISTERED()");
        sheet.Cell("B2").Value(66);
        sheet.SetDynamicArrayFormula("D1", "CHAR(XLOOKUP({\"a\";\"b\"},A1:A2,B1:B2,,3))");

        workbook.Calculate();

        Assert.False(sheet.TryGetCachedFormulaValue(1, 4, out _));
        Assert.Null(sheet.Cell("D2").GetValue().Value);
    }

    [Fact]
    public void FormulaEvaluator_RegexReplaceBoundsTheTotalSpilledText() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        sheet.SetDynamicArrayFormula("A1", "REGEXREPLACE(SEQUENCE(100),\".+\",REPT(\"x\",32767))");

        workbook.Calculate();

        Assert.False(sheet.TryGetCachedFormulaValue(1, 1, out _));
        Assert.Null(sheet.Cell("A2").GetValue().Value);
    }

    [Fact]
    public void TableOfContentsRefreshPreservesDirectWorksheetReferences() {
        using var workbook = ExcelDocument.Create();
        var summary = workbook.AddSheet("Summary");
        workbook.AddTableOfContents();
        summary.Cell("A1").Formula("'TOC'!A1");

        workbook.AddTableOfContents();
        workbook.Calculate();

        Assert.Equal("'TOC'!A1", summary.GetFormulaText(1, 1));
        Assert.Equal("Workbook Navigation", summary.Cell("A1").GetValue().Value);
    }

    [Theory]
    [InlineData(true, 7d)]
    [InlineData(false, 11d)]
    public void FormulaEvaluator_DatabaseLogicalCriteriaMatchOnlyLogicalFields(bool criterion, double expected) {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        sheet.Cell("A1").Value("Flag");
        sheet.Cell("B1").Value("Amount");
        sheet.Cell("A2").Value(true);
        sheet.Cell("A3").Value(false);
        sheet.Cell("A4").Value(1);
        sheet.Cell("A5").Value(0);
        sheet.Cell("B2").Value(7);
        sheet.Cell("B3").Value(11);
        sheet.Cell("B4").Value(13);
        sheet.Cell("B5").Value(19);
        sheet.Cell("D1").Value("Flag");
        sheet.Cell("D2").Value(criterion);
        sheet.Cell("E1").Formula("DSUM(A1:B5,\"Amount\",D1:D2)");

        workbook.Calculate();

        Assert.Equal(expected, sheet.Cell("E1").GetValue().Value);
    }
}
