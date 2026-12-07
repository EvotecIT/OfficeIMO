using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;
public partial class Excel {
    [Theory]
    [InlineData("1900", false)]
    [InlineData("1904", true)]
    public void FormulaEvaluator_MaturityDayFractionsMatchDesktopExcelCaches(string epoch, bool date1904) {
        var addresses = new List<string>(544);
        for (int row = 2; row <= 137; row++) {
            for (int column = 9; column <= 12; column++) addresses.Add(ExcelA1.CellReference(row, column));
        }
        AssertMaturityQuoteWorkbook("maturity-day-fractions-" + epoch, "Maturity", date1904, addresses, 544);
    }

    [Theory]
    [InlineData("1900", false)]
    [InlineData("1904", true)]
    public void FormulaEvaluator_MaturitySecurityQuotesMatchDesktopExcelCaches(string epoch, bool date1904) {
        string cases = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "maturity-quotes-cases.tsv");
        AssertMaturityQuoteWorkbook("discounted-quotes-" + epoch, "Financial", date1904, File.ReadAllLines(cases), 317);
    }

    private void AssertMaturityQuoteWorkbook(string name, string sheetName, bool date1904,
        IReadOnlyList<string> addresses, int expectedCount) {
        string fixtures = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus");
        string source = Path.Combine(fixtures, name + ".xlsx");
        string output = Path.Combine(_directoryWithFiles, name + ".xlsx");
        using (var workbook = ExcelDocument.Load(source)) {
            workbook.ClearCachedFormulaResults();
            workbook.Calculate();
            workbook.Save(output);
        }

        using var native = SpreadsheetDocument.Open(source, false);
        using var recalculated = SpreadsheetDocument.Open(output, false);
        Assert.Equal(date1904, native.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value ?? false);
        Assert.Equal(date1904, recalculated.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value ?? false);
        var expected = ReadSecurityQuoteCells(native, sheetName);
        var actual = ReadSecurityQuoteCells(recalculated, sheetName);
        Assert.Equal(expectedCount, addresses.Count);
        foreach (string address in addresses) {
            string location = name + "!" + address;
            Cell oracle = expected[address];
            Assert.True(actual.TryGetValue(address, out Cell? result), $"Missing recalculated cell for {location}.");
            AssertSecurityQuoteCache(oracle, result!, location);
        }
    }
}
