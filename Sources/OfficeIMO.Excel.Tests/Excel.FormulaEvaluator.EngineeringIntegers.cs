using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData("engineering-integer-native.xlsx", "Radix conversions", "E", 155)]
    [InlineData("engineering-integer-native.xlsx", "Bitwise", "E", 91)]
    [InlineData("engineering-integer-boundaries-native.xlsx", "Excel Oracle", "C", 210)]
    public void FormulaEvaluator_EngineeringIntegersMatchDesktopExcelCaches(string fixture, string sheet, string column, int expectedCount) {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
        string output = Path.Combine(_directoryWithFiles, $"{sheet}-engineering-integers.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadEngineeringIntegerCells(native, sheet)
            .Where(cell => cell.CellFormula is not null && cell.CellReference!.Value!.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9') == column)
            .ToArray();
        var actual = ReadEngineeringIntegerCells(recalculated, sheet).ToDictionary(cell => cell.CellReference!.Value!);
        Assert.Equal(expectedCount, expected.Length);
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            string location = $"{sheet}!{address} ({oracle.CellFormula!.Text})";
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            Assert.Equal(oracle.CellFormula.Text, result!.CellFormula!.Text);
            Assert.True((oracle.DataType?.Value ?? CellValues.Number) == (result.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
            Assert.True(oracle.CellValue!.Text == result.CellValue?.Text, $"{location} yielded {result.CellValue?.Text}, expected {oracle.CellValue.Text}.");
        }
    }

    private static IEnumerable<Cell> ReadEngineeringIntegerCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
