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
    public void FormulaEvaluator_LambdaCallsMatchDesktopExcelCaches(string fixture, string addresses, string sheetName = "Lexical Values") {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, "Lambda-" + fixture);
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

    private static IEnumerable<Cell> ReadLambdaResultCells(SpreadsheetDocument workbook, string name) {
        var part = workbook.WorkbookPart!;
        var sheet = part.Workbook!.Sheets!.Elements<Sheet>().Single(item => item.Name == name);
        return ((WorksheetPart)part.GetPartById(sheet.Id!)).Worksheet!.Descendants<Cell>();
    }
}
