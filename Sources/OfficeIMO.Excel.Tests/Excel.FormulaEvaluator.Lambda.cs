using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("lexical-values.xlsx", "E19 E20 E21 F21 G21 E22 E23 F23 G23 E24 F24 E25 E26 J1 J2 J4 J5 K4 K5")]
    [InlineData("named-lambdas.xlsx", "Q1 Q2 Q3 Q4 Q5 R5 S5 Q6 R6 S6")]
    public void FormulaEvaluator_LambdaCallsMatchDesktopExcelCaches(string fixture, string addresses) {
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
        var expectedCells = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        var actualCells = recalculated.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
        foreach (string address in addresses.Split(' ')) {
            Cell expected = expectedCells[address];
            Assert.True(actualCells.TryGetValue(address, out Cell? actual), $"Missing {address}.");
            Assert.Equal(expected.DataType?.Value ?? CellValues.Number, actual!.DataType?.Value ?? CellValues.Number);
            Assert.True(expected.CellValue?.Text == actual.CellValue?.Text && actual.CellValue != null,
                $"{address} yielded {actual.CellValue?.Text}, expected {expected.CellValue?.Text}.");
            if (expected.DataType?.Value == CellValues.Error) {
                string range = address + ":" + address;
                Assert.Equal(nativeReader.GetSheet("Lexical Values").ReadRange(range)[0, 0],
                    actualReader.GetSheet("Lexical Values").ReadRange(range)[0, 0]);
            }
            Assert.Equal(NormalizeLetSpillRange(expected.CellFormula?.Reference?.Value),
                NormalizeLetSpillRange(actual.CellFormula?.Reference?.Value));
        }
    }
}
