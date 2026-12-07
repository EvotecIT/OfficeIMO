using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Theory]
    [InlineData("1900", false)]
    [InlineData("1904", true)]
    public void FormulaEvaluator_DiscountedSecurityQuotesMatchDesktopExcelCaches(string epoch, bool date1904) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "discounted-quotes-" + epoch + ".xlsx");
        string output = Path.Combine(_directoryWithFiles, "DiscountedSecurityQuotes" + epoch + ".xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        Assert.Equal(date1904, native.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value ?? false);
        Assert.Equal(date1904, recalculated.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value ?? false);
        var expected = ReadDiscountedQuoteCells(native);
        var actual = ReadDiscountedQuoteCells(recalculated);
        string[][] cases = File.ReadAllLines(Path.Combine(fixtures, "discounted-quotes-cases.tsv"))
            .Select(line => line.Split('\t')).ToArray();
        Assert.Equal(320, cases.Length);
        foreach (string[] fields in cases) {
            string address = fields[0];
            string location = $"{epoch}!{address} ({fields[1]})";
            Cell oracle = expected[address];
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            Assert.Equal(oracle.CellFormula!.Text, result!.CellFormula!.Text);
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
        }
    }

    private static Dictionary<string, Cell> ReadDiscountedQuoteCells(SpreadsheetDocument document) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == "Financial");
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
    }
}
