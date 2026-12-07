using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void FormulaEvaluator_ExtraScalarMathMatchesDesktopExcelCaches() {
        string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "scalar-math-rounding-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, "scalar-math.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        var expected = ReadExtraScalarMathCells(native);
        var actual = ReadExtraScalarMathCells(recalculated).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in expected) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || address.Length < 2 || address[0] != 'D' || !char.IsDigit(address[1])) continue;
            // The fixture retains regional text and cases that require a separate NUMBERVALUE calculation.
            if (address is "D37" or "D147" or "D34" or "D36" or "D121" or "D146") continue;
            string location = $"Math!{address} ({oracle.CellFormula.Text})";
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            Assert.Equal(oracle.CellFormula.Text, result!.CellFormula!.Text);
            CellValues kind = oracle.DataType?.Value ?? CellValues.Number;
            Assert.True(kind == (result.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
            Assert.True(result.CellValue != null, $"Missing cache value for {location}.");
            string before = oracle.CellValue!.Text;
            string after = result.CellValue!.Text;
            if (kind == CellValues.Number) {
                double expectedNumber = double.Parse(before, CultureInfo.InvariantCulture);
                double actualNumber = double.Parse(after, CultureInfo.InvariantCulture);
                Assert.True(Math.Abs(actualNumber - expectedNumber) <= Math.Abs(expectedNumber) * 2e-14,
                    $"{location} yielded {after}, expected {before}.");
            } else {
                Assert.True(before == after, $"{location} yielded {after}, expected {before}.");
            }
            compared++;
        }
        Assert.Equal(138, compared);
    }

    private static IEnumerable<Cell> ReadExtraScalarMathCells(SpreadsheetDocument document) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == "Math");
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
