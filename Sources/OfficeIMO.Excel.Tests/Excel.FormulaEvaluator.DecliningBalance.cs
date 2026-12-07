using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("declining-balance.xlsx", "DB", 50)]
        [InlineData("declining-balance.xlsx", "VDB", 51)]
        [InlineData("fractional-dollars-ispmt.xlsx", "DB-VDB", 32)]
        public void FormulaEvaluator_DecliningBalanceMatchesExcelTypedCaches(string fixture, string sheetName, int count) {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", fixture);
            string output = Path.Combine(_directoryWithFiles, sheetName + "-" + fixture);
            using (var document = ExcelDocument.Load(source)) {
                document.ClearCachedFormulaResults();
                document.Calculate();
                document.Save(output);
            }

            using var native = SpreadsheetDocument.Open(source, false);
            using var recalculated = SpreadsheetDocument.Open(output, false);
            AssertDecliningBalanceCaches(native, recalculated, sheetName, count);
        }

        private static void AssertDecliningBalanceCaches(SpreadsheetDocument native, SpreadsheetDocument recalculated,
            string sheetName, int count) {
            static Dictionary<string, Cell> GetCells(SpreadsheetDocument package, string name) {
                var workbook = package.WorkbookPart!;
                var sheet = workbook.Workbook!.Sheets!.Elements<Sheet>().Single(candidate => candidate.Name!.Value == name);
                return ((WorksheetPart)workbook.GetPartById(sheet.Id!.Value!)).Worksheet!.Descendants<Cell>()
                    .Where(cell => cell.CellReference!.Value!.StartsWith("B", StringComparison.Ordinal) && cell.CellFormula != null)
                    .ToDictionary(cell => cell.CellReference!.Value!);
            }

            var expected = GetCells(native, sheetName);
            var actual = GetCells(recalculated, sheetName);
            Assert.Equal(count, expected.Count);
            foreach (var item in expected) {
                var saved = actual[item.Key];
                var kind = item.Value.DataType?.Value ?? CellValues.Number;
                Assert.True(kind == (saved.DataType?.Value ?? CellValues.Number), $"{sheetName}!{item.Key} has the wrong cache type.");
                var excelValue = item.Value.CellValue!.Text;
                var calculatedValue = saved.CellValue!.Text;
                if (kind == CellValues.Number) {
                    double excelNumber = double.Parse(excelValue, CultureInfo.InvariantCulture);
                    double calculatedNumber = double.Parse(calculatedValue, CultureInfo.InvariantCulture);
                    Assert.True(Math.Abs(excelNumber - calculatedNumber) <= Math.Abs(excelNumber) * 2e-15,
                        $"{sheetName}!{item.Key}: Excel={excelValue}, OfficeIMO={calculatedValue}.");
                } else {
                    Assert.Equal(excelValue, calculatedValue);
                }
            }
        }
    }
}
