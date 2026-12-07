using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(1900, "regular-bond", "Regular Bonds", 'N', 1088)]
    [InlineData(1904, "regular-bond", "Regular Bonds", 'N', 1088)]
    [InlineData(1900, "one-coupon-yield", "Calendar controls", 'K', 240)]
    [InlineData(1904, "one-coupon-yield", "Calendar controls", 'K', 240)]
    [InlineData(1900, "one-coupon-yield", "Numeric serial controls", 'K', 480)]
    [InlineData(1904, "one-coupon-yield", "Numeric serial controls", 'K', 480)]
    public void FormulaEvaluator_RegularBondsMatchDesktopExcelCaches(int epoch, string fixture, string sheetName, char lastColumn, int expectedCount) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, $"{fixture}-{epoch}-native.xlsx");
        string output = Path.Combine(_directoryWithFiles, $"{fixture}-{epoch}-{sheetName}.xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        Assert.Equal(epoch == 1904, native.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value ?? false);
        Assert.Equal(epoch == 1904, recalculated.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value ?? false);
        var actual = ReadRegularBondOracleCells(recalculated, sheetName).ToDictionary(cell => cell.CellReference!.Value!);
        int compared = 0;
        foreach (Cell oracle in ReadRegularBondOracleCells(native, sheetName)) {
            string address = oracle.CellReference!.Value!;
            if (oracle.CellFormula is null || address.Length < 2 || address[0] < 'J' || address[0] > lastColumn || !char.IsDigit(address[1])) continue;
            int row = int.Parse(address.Substring(1), CultureInfo.InvariantCulture);
            // These three controls use regional numeric text instead of numeric coupon rates.
            if (sheetName == "Regular Bonds" && row is >= 205 and <= 207) continue;
            string location = $"{epoch}:{sheetName}!{address} ({oracle.CellFormula.Text})";
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            Assert.Equal(oracle.CellFormula.Text, result!.CellFormula!.Text);
            CellValues kind = oracle.DataType?.Value ?? CellValues.Number;
            Assert.True(kind == (result.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
            Assert.True(result.CellValue != null, $"Missing cache value for {location}.");
            string before = oracle.CellValue!.Text;
            string after = result.CellValue!.Text;
            if (kind == CellValues.Number) {
                double expected = double.Parse(before, CultureInfo.InvariantCulture);
                double parsed = double.Parse(after, CultureInfo.InvariantCulture);
                // Excel's iterative YIELD calculation can stop at an approximate root.
                double tolerance = address[0] is 'K' or 'N' ? 6e-11 : Math.Abs(expected) * 2e-14;
                Assert.True(Math.Abs(parsed - expected) <= tolerance, $"{location} yielded {after}, expected {before}.");
            } else {
                Assert.True(before == after, $"{location} yielded {after}, expected {before}.");
            }
            compared++;
        }
        Assert.Equal(expectedCount, compared);
    }

    private static IEnumerable<Cell> ReadRegularBondOracleCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>();
    }
}
