using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("lexical-values.xlsx", "E19 E20 E21 F21 G21 E22 E23 F23 G23 E24 F24 E25 E26 J1 J2 J4 J5 K4 K5")]
    [InlineData("named-lambdas.xlsx", "Q1 Q2 Q3 Q4 Q5 R5 S5 Q6 R6 S6")]
    [InlineData("lambda-review.xlsx", "B2 B3 B4 B5 B6 B7 B8 B9 B10 B11 C11 D11 B12 C12 B13 C13 B14 B15 B16 B17 B18 B19 B20 C20 B21 C21 B22 B23 B24 B25 B26 B29 B30 B31 B32 C32 D32 B33 C33 D33 B34 C34 D34 B36 C36 D36 B37 C37 D37 B38 C38 D38 B40 B41", "Cases")]
    [InlineData("lambda-aggregate-and-closure.xlsx", "A1 B1 D1 E1 G1 H1 I1 A2 B2 D2 E2 G2 H2 I2 A4 D4 G4 H4 I4 G5 H5 I5 A7 D7 G7 H7 I7 G8 H8 I8 A10 D10 G10 H10 I10 G11 H11 I11 A13 D13 G13 H13 I13 G14 H14 I14", "LAMBDA Aggregates")]
    [InlineData("lambda-aggregate-and-closure.xlsx", "A1 A2 A3 A4", "LAMBDA Closures")]
    [InlineData("lambda-aggregate-and-closure.xlsx", "A1 A2 A3", "Callable Alone")]
    public void FormulaEvaluator_LambdaCallsMatchDesktopExcelCaches(string fixture, string addresses, string sheetName = "Lexical Values") {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, sheetName + "-" + fixture);
        using (var document = ExcelDocument.Load(source)) {
            document.ClearCachedFormulaResults();
            document.Calculate();
            document.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        using var nativeReader = ExcelDocumentReader.Open(source);
        using var actualReader = ExcelDocumentReader.Open(output);
        var expectedCells = ReadLambdaResultCells(native, sheetName)
            .ToDictionary(cell => cell.CellReference!.Value!);
        var actualCells = ReadLambdaResultCells(recalculated, sheetName)
            .ToDictionary(cell => cell.CellReference!.Value!);
        foreach (string address in addresses.Split(' ')) {
            Cell expected = expectedCells[address];
            Assert.True(actualCells.TryGetValue(address, out Cell? actual), $"Missing {address}.");
            Assert.Equal(expected.DataType?.Value ?? CellValues.Number, actual!.DataType?.Value ?? CellValues.Number);
            Assert.True(expected.CellValue?.Text == actual.CellValue?.Text && actual.CellValue != null,
                $"{address} yielded {actual.CellValue?.Text}, expected {expected.CellValue?.Text}.");
            if (expected.DataType?.Value == CellValues.Error) {
                string range = address + ":" + address;
                Assert.Equal(nativeReader.GetSheet(sheetName).ReadRange(range)[0, 0],
                    actualReader.GetSheet(sheetName).ReadRange(range)[0, 0]);
            }
            Assert.Equal(NormalizeLetSpillRange(expected.CellFormula?.Reference?.Value),
                NormalizeLetSpillRange(actual.CellFormula?.Reference?.Value));
        }
    }

    // Excel saved the same formulas as array formulas, where x is the whole range, and in ordinary cells, where it is @x.
    [Fact]
    public void FormulaEvaluator_ParametersInOrdinaryCellsAreSingleValues() {
        using var document = ExcelDocument.Load(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", "single-parameter.xlsx"));
        ExcelSheet sheet = document["Calls"];
        sheet.Cell(6, 5).Formula("LAMBDA(x,x*2)(C6:C8)");
        sheet.Cell(7, 6).Formula("SUM(LET(x,{4;5},x*2))");
        sheet.Cell(7, 7).Formula("LET(x,C6:C8,x)");
        document.ClearCachedFormulaResults();

        document.Calculate();

        Assert.Equal("12 #VALUE! #VALUE! 12 4 6 12 12", Values(1, 1, 2, 3, 6, 7, 8, 9, 10));
        Assert.Equal("2 4 6", Values(5, 6, 7, 8)); // stored as an array formula
        Assert.Equal("8", Values(6, 7));
        Assert.Equal("2", Values(7, 7));

        string Values(int column, params int[] rows) => string.Join(" ", rows.Select(row => sheet.Cell(row, column).GetValue<string>()));
    }

    private static IEnumerable<Cell> ReadLambdaResultCells(SpreadsheetDocument workbook, string name) {
        var part = workbook.WorkbookPart!;
        var sheet = part.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name == name);
        return ((WorksheetPart)part.GetPartById(sheet.Id!)).Worksheet!.Descendants<Cell>();
    }
}
