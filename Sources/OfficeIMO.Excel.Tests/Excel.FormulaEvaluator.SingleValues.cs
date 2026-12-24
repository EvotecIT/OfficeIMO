using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Results Excel stores for ranges, arrays and text in places that take one value, evaluated in row 2, column H.</summary>
public sealed class ExcelSingleValueFormulaTests {
    [Theory]
    // An array constant gives its first element, and so does an array INDEX returns.
    [InlineData("{100;200;300}", "100")]
    [InlineData("INDEX(Block+Block,1)", "10")]
    [InlineData("INDEX({1,2;3,4},{2,1},2)", "4")]
    [InlineData("INDEX(MMULT({1,2;3,4},{5,6;7,8})+1,Z1,Z2)", "20")]
    // References joined by an operator, a name or a function.
    [InlineData("A1:B1 D1:D9", "#NULL!")]
    [InlineData("(A5:B5 A4:B6)", "#VALUE!")]
    [InlineData("SUM(First:B2)", "42")]
    [InlineData("SUM((A1,IFS(FALSE,A2,TRUE,A2:A3)))", "21")]
    [InlineData("SUM((A1,SWITCH(1,1,A2)))", "12")]
    [InlineData("SUM((A1,XLOOKUP(7,A1:A3,B1:B3)))", "25")]
    [InlineData("ROWS(B1:XLOOKUP(7,Z1:Z10000,Y1:Y10000))", "10000")]
    [InlineData("COUNT((A1,A2%))", "0")]
    [InlineData("COUNT(OFFSET(A1,-1,0))", "0")]
    // Arguments that take one value read the cell beside the formula, except for functions with a rule of their own.
    [InlineData("OFFSET(A1,\"1.9\",\"1.2\")", "20")]
    [InlineData("OFFSET(A1,E1:E3,0)", "9")]
    [InlineData("INDIRECT(F1:F3)", "30")]
    [InlineData("INDIRECT(G1:G3)", "#REF!")]
    [InlineData("DOLLAR(A1:A3)", "$7.00")]
    [InlineData("DOLLAR(D1)", "$1.00")]
    [InlineData("USDOLLAR(1234.5)", "$1,234.50")]
    [InlineData("USDOLLAR(1E307,-308)", "$0")]
    [InlineData("ISNONTEXT(C5:C9)", "1")]
    [InlineData("ISNONTEXT(C1:C3)", "0")]
    [InlineData("T(C1:C3)", "apple")]
    [InlineData("T(A1:C1)", "")]
    [InlineData("SQRTPI(A1:A3)", "#VALUE!")]
    [InlineData("QUOTIENT(1,A1:A3)", "#VALUE!")]
    // One value has one row and column.
    [InlineData("ROWS(1+ROUND(1,1))", "1")]
    [InlineData("TRANSPOSE(INDEX(A1,1,1))", "5")]
    [InlineData("TRANSPOSE(MMULT({1,2;3,4},{5,6;7,8}))", "19")]
    // Text where a number or logical value belongs.
    [InlineData("MODE(\"1\",1,1,2)", "#VALUE!")]
    [InlineData("VLOOKUP(5,A1:C3,2,D2)", "#VALUE!")]
    [InlineData("\"18 Jan 2019\"+0", "43483")]
    // Boundaries of single functions.
    [InlineData("SUMX2PY2(C1:C3,A1:A3)", "#DIV/0!")]
    [InlineData("COUPDAYS(39969,40592,2,1)", "181")]
    [InlineData("ROMAN(49,2)", "IL")]
    [InlineData("ISO.CEILING(2,2/15)", "2")]
    [InlineData("TEXT(1.0032134,\"hh:mm:ss\")", "00:04:38")]
    [InlineData("TEXT(1.0032134,\"hh:mm\")", "00:04")]
    [InlineData("TEXT(46027+1.4996/86400,\"hh:mm:ss\")", "00:00:01")]
    public void Formulas_with_one_value_match_Excel(string formula, string expected) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        double[,] numbers = { { 5, 10 }, { 7, 20 }, { 9, 30 } };
        string[] fruit = { "apple", "pear", "fig" };
        for (int row = 1; row <= 3; row++) {
            sheet.Cell(row, 1).Value(numbers[row - 1, 0]);
            sheet.Cell(row, 2).Value(numbers[row - 1, 1]);
            sheet.Cell(row, 3).Value(fruit[row - 1]);
            sheet.Cell(row, 5).Value(row);
        }
        sheet.Cell(1, 4).Value(true);
        sheet.Cell(2, 4).Value("true");
        sheet.Cell(2, 6).Value("B3");
        // The found row is far below the last value of the returned column.
        sheet.Cell(10000, 26).Value(7);
        sheet.Cell(1, 25).Value(1);
        document.SetNamedRange("Block", "Data!A1:B2");
        document.SetNamedRange("First", "Data!A1");
        sheet.Cell(2, 8).Formula(formula);

        document.Calculate();

        Assert.True(sheet.TryGetCachedFormulaValue(2, 8, out string? value));
        Assert.Equal(expected, value);
    }

    [Theory]
    [InlineData("a", "Text")]
    [InlineData("b", "#VALUE!")]
    [InlineData("c", "#NUM!")]
    public void DGET_leaves_out_matching_records_with_an_empty_field(string key, string expected) {
        using var document = CreateRecords();
        ExcelSheet sheet = document["Data"];
        sheet.Cell(2, 4).Value(key);
        sheet.Cell(1, 6).Formula("DGET(A1:B7,\"Value\",D1:D2)");

        document.Calculate();

        sheet.TryGetCachedFormulaValue(1, 6, out string? value);
        Assert.Equal(expected, value);
    }

    [Fact]
    public void An_empty_text_criterion_matches_every_text_and_no_empty_cell() {
        using var document = CreateRecords();
        ExcelSheet sheet = document["Data"];
        sheet.Cell(8, 2).Value(1);
        sheet.Cell(2, 4).Formula("\"\"");
        sheet.Cell(1, 6).Formula("DCOUNTA(A1:B8,,D1:D2)");

        document.Calculate();

        sheet.TryGetCachedFormulaValue(1, 6, out string? value);
        Assert.Equal("6", value);
    }

    [Theory]
    [InlineData("ISNONTEXT(A1:A3)")] // the cell beside the formula holds a function that was never calculated
    [InlineData("USDOLLAR(1.7976931348623157E308,-299)")] // rounds past the largest number
    public void Formulas_without_a_certain_result_keep_the_stored_one(string formula) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(2, 1).Value("text");
        sheet.Cell(2, 1).Formula("UNKNOWN()");
        sheet.Cell(2, 8).Value(42);
        sheet.Cell(2, 8).Formula(formula);

        document.Calculate();

        sheet.TryGetCachedFormulaValue(2, 8, out string? value);
        Assert.Equal("42", value);
    }

    private static ExcelDocument CreateRecords() {
        var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        string?[,] records = {
            { "Key", "Value" }, { "a", null }, { "a", "Text" }, { "a", null }, { "b", null }, { "c", "One" }, { "c", "Two" }
        };
        for (int row = 0; row < records.GetLength(0); row++)
            for (int column = 0; column < 2; column++)
                if (records[row, column] is string text) sheet.Cell(row + 1, column + 1).Value(text);
        sheet.Cell(1, 4).Value("Key");
        return document;
    }
}
