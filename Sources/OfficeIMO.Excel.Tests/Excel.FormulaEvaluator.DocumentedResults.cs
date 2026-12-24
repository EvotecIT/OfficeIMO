using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Results and errors Microsoft documents for functions, and the ones every Excel version gives for operators.</summary>
public sealed class ExcelFormulaDocumentedResultTests {
    [Theory]
    // Zero has no zeroth power and no negative one.
    [InlineData("0^0", "#NUM!")]
    [InlineData("POWER(0,0)", "#NUM!")]
    [InlineData("0^-1", "#DIV/0!")]
    [InlineData("POWER(0,-2)", "#DIV/0!")]
    [InlineData("SUM(IFERROR({0,2}^-1,9))", "9.5")]
    [InlineData("MROUND(5,-2)", "#NUM!")]
    // More variables than observations: constant ones add nothing, so the mean remains as the intercept.
    [InlineData("INDEX(LINEST({1;2},{1;1}^SEQUENCE(1,16384)),1,16385)", "1.5")]
    [InlineData("MROUND(-1E-200,1E-200)", "#NUM!")]
    // There are no dates before the first day of the workbook, and decimals in month, day and time counts are dropped.
    [InlineData("EDATE(40,-5)", "#NUM!")]
    [InlineData("EDATE(DATE(2024,1,31),1.9)", "45351")]
    [InlineData("EDATE(DATE(9999,12,1),1)", "#NUM!")]
    [InlineData("EOMONTH(1,-2)", "#NUM!")]
    [InlineData("TIME(-1,0,0)", "#NUM!")]
    [InlineData("TIME(12.9,0,0)", "0.5")]
    [InlineData("WORKDAY(1,-5)", "#NUM!")]
    [InlineData("WORKDAY(DATE(2024,1,1),1.9)", "45293")]
    [InlineData("WORKDAY.INTL(DATE(2012,1,1),30,0)", "#NUM!")]
    [InlineData("WORKDAY.INTL(DATE(2012,1,1),30,\"1111111\")", "#VALUE!")]
    [InlineData("WORKDAY.INTL(DATE(2012,1,1),1,,DATE(2012,1,2))", "40911")]
    [InlineData("WEEKDAY(DATE(2024,1,1),11)", "1")]
    [InlineData("WEEKDAY(DATE(2024,1,1),12)", "7")]
    [InlineData("WEEKDAY(DATE(2024,1,7),17)", "1")]
    [InlineData("WEEKDAY(DATE(2024,1,1),4)", "#NUM!")]
    [InlineData("DATEDIF(1,2,\"X\")", "#NUM!")]
    [InlineData("TIMEVALUE(\"noon\")", "#VALUE!")]
    // A payment that never settles the amount.
    [InlineData("NPER(0.1,-100,2000)", "#NUM!")]
    [InlineData("PMT(0.1,0,100)", "#NUM!")]
    // Nothing matches and there is no default.
    [InlineData("IFS(FALSE,1)", "#N/A")]
    [InlineData("SWITCH(1,2,3)", "#N/A")]
    [InlineData("TEXTBEFORE(\"abc\",\"x\")", "#N/A")]
    [InlineData("TEXTAFTER(\"abc\",\"b\",2)", "#N/A")]
    [InlineData("TEXTAFTER(\"abc\",\"b\",9)", "#VALUE!")]
    [InlineData("TEXTAFTER(\"abc\",\"\")", "abc")]
    // Text converts to the number, amount, fraction or date it spells.
    [InlineData("VALUE(\"$1,000\")", "1000")]
    [InlineData("VALUE(\"-$5.50\")", "-5.5")]
    [InlineData("VALUE(\"-1 1/2\")", "-1.5")]
    [InlineData("VALUE(\"$\")", "#VALUE!")]
    [InlineData("\"1,000\"+1", "1001")]
    [InlineData("\"50%\"*2", "1")]
    // Aggregates read text written as an argument and leave out text in cells and arrays.
    [InlineData("SUM(\"$5\",1)", "6")]
    [InlineData("MAX(\"2020-01-01\",1)", "43831")]
    [InlineData("SUM(\"a\",1)", "#VALUE!")]
    [InlineData("AVERAGE(IF(TRUE,\"a\"),1)", "#VALUE!")]
    [InlineData("SUM({\"a\",1})", "1")]
    [InlineData("SUM(Data!A1,1)", "1")]
    [InlineData("COUNT(\"a\",\"5\",1)", "2")]
    // An omitted argument keeps its position.
    [InlineData("ROUND(PMT(0.01,12,,1000),6)", "-78.848789")]
    [InlineData("ROUND(FV(0.01,12,-100,,1),4)", "1280.9328")]
    [InlineData("ROUND(NPER(0.01,,1000,-2000),4)", "69.6607")]
    [InlineData("DATE(2024,,1)", "45261")]
    [InlineData("AVERAGE(1,,2)", "1")]
    [InlineData("COUNT(1,,2)", "3")]
    [InlineData("SUBSTITUTE(\"aba\",\"a\",,1)", "ba")]
    [InlineData("TEXTJOIN(,TRUE,\"a\",\"b\")", "ab")]
    [InlineData("TEXTAFTER(\"a red Red hat\",\"RED \",,1)", "Red hat")]
    [InlineData("NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,5),)", "5")]
    public void Formulas_give_the_documented_result(string formula, string expected) {
        using var document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 1).Value("a");
        ExcelSheet sheet = document.AddSheet("Calc");
        sheet.Cell(1, 1).Formula(formula);
        document.Calculate();
        Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? value), formula);
        Assert.Equal(expected, value);
    }

    [Theory]
    [InlineData("TEXTAFTER(\"a-b_c\",{\"-\",\"_\"},2)")]
    [InlineData("TEXTAFTER(\"\",\"x\")")]
    public void Text_searches_without_one_documented_result_are_left_to_Excel(string formula) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Calc");
        sheet.Cell(1, 1).Formula(formula);
        Assert.Equal(0, document.Calculate());
    }
}
