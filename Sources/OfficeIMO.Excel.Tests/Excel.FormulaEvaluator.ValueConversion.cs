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
    public void FormulaEvaluator_ValueConversionMatchesDesktopExcelCaches(string epoch, bool date1904) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, "value-conversion-" + epoch + ".xlsx");
        string output = Path.Combine(_directoryWithFiles, "ValueConversion" + epoch + ".xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        Assert.Equal(date1904, native.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value ?? false);
        Assert.Equal(date1904, recalculated.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value ?? false);
        string[][] cases = File.ReadAllLines(Path.Combine(fixtures, "value-conversion-cases.tsv"))
            .Select(line => line.Split('\t')).ToArray();
        Assert.Equal(93, cases.Length);
        int checkedCells = 0;
        foreach (var group in cases.GroupBy(fields => fields[0])) {
            var expected = ReadValueConversionCells(native, group.Key);
            var actual = ReadValueConversionCells(recalculated, group.Key);
            foreach (string[] fields in group) {
                string anchor = fields[1];
                string location = $"{epoch}!{group.Key}!{anchor} ({fields[2]})";
                Cell oracle = expected[anchor];
                Assert.True(actual.TryGetValue(anchor, out Cell? result), $"Missing recalculated cell for {location}.");
                Assert.Equal(oracle.CellFormula!.Text, result!.CellFormula!.Text);
                string range = oracle.CellFormula.Reference?.Value ?? anchor;
                string actualRange = result.CellFormula.Reference?.Value ?? anchor;
                Assert.Equal(range == anchor + ":" + anchor ? anchor : range,
                    actualRange == anchor + ":" + anchor ? anchor : actualRange);
                if (!ExcelA1.TryParseRange(range, out int r1, out int c1, out int r2, out int c2)) {
                    (r1, c1) = ExcelA1.ParseCellRef(anchor);
                    (r2, c2) = (r1, c1);
                }
                for (int row = r1; row <= r2; row++) {
                    for (int col = c1; col <= c2; col++) {
                        string address = ExcelA1.CellReference(row, col);
                        if (fields.Length == 4 && address == fields[3]) continue;
                        Assert.True(actual.TryGetValue(address, out Cell? recalculatedCell), $"Missing {location} at {address}.");
                        AssertValueConversionCache(expected[address], recalculatedCell!, location + " " + address);
                        checkedCells++;
                    }
                }
            }
        }
        Assert.Equal(103, checkedCells);
    }

    private static void AssertValueConversionCache(Cell expected, Cell actual, string location) {
        CellValues kind = expected.DataType?.Value ?? CellValues.Number;
        Assert.True(kind == (actual.DataType?.Value ?? CellValues.Number), $"Wrong cache type for {location}.");
        Assert.True(actual.CellValue != null, $"Missing cache value for {location}.");
        string before = expected.CellValue!.Text;
        string after = actual.CellValue!.Text;
        if (kind == CellValues.Number) {
            double expectedValue = double.Parse(before, CultureInfo.InvariantCulture);
            double actualValue = double.Parse(after, CultureInfo.InvariantCulture);
            Assert.True(Math.Abs(actualValue - expectedValue) <= Math.Abs(expectedValue) * 1e-14,
                $"{location} yielded {after}, expected {before}.");
        } else {
            Assert.True(before == after, $"{location} yielded {after}, expected {before}.");
        }
    }

    private static Dictionary<string, Cell> ReadValueConversionCells(SpreadsheetDocument document, string sheetName) {
        var workbook = document.WorkbookPart!;
        var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == sheetName);
        return ((WorksheetPart)workbook.GetPartById(sheet.Id!)).Worksheet!.GetFirstChild<SheetData>()!.Descendants<Cell>()
            .ToDictionary(cell => cell.CellReference!.Value!);
    }
}
