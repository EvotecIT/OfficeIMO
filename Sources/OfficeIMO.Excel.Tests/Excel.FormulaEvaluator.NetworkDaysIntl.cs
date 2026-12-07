using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("1900", ExcelDateSystem.NineteenHundred)]
        [InlineData("1904", ExcelDateSystem.NineteenFour)]
        public void FormulaEvaluator_NetworkDaysIntlMatchesExcelCachesAcrossDateSystems(string era, ExcelDateSystem dateSystem) {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", $"networkdays-intl-{era}.xlsx");
            string output = Path.Combine(_directoryWithFiles, $"NetworkDaysIntl{era}.xlsx");

            using var native = SpreadsheetDocument.Open(source, false);
            var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellReference!.Value!.StartsWith("C", StringComparison.Ordinal) && cell.CellFormula != null)
                .ToArray();
            Assert.Equal(40, expected.Length);

            using (var document = ExcelDocument.Create()) {
                document.DateSystem = dateSystem;
                var sheet = document.AddSheet("Workdays");
                sheet.Cell(1, 1).Value(7);
                sheet.Cell(2, 1).Value(7.9);
                sheet.Cell(4, 1).Value(8);
                sheet.Cell(5, 1).Formula("NA()");
                sheet.Cell(6, 1).Value("bad holiday");
                sheet.Cell(7, 1).Value(-1);
                sheet.Cell(8, 1).Value(2958466);
                sheet.Cell(9, 1).Formula("TRUE()");
                foreach (Cell cell in expected) {
                    var (row, column) = ExcelA1.ParseCellRef(cell.CellReference!.Value!);
                    sheet.Cell(row, column).Formula(cell.CellFormula!.Text);
                }
                Assert.Equal(expected.Length + 2, document.Calculate());
                document.Save(output);
            }

            using var saved = SpreadsheetDocument.Open(output, false);
            var actual = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellFormula != null)
                .ToDictionary(cell => cell.CellReference!.Value!);
            foreach (Cell cell in expected) {
                Assert.True(actual.TryGetValue(cell.CellReference!.Value!, out Cell? result), $"Missing {cell.CellReference!.Value}.");
                var expectedCache = LookupOracleCache(native, cell);
                var actualCache = LookupOracleCache(saved, result!);
                Assert.True(expectedCache == actualCache,
                    $"{era}!{cell.CellReference!.Value}: Excel={expectedCache}, OfficeIMO={actualCache}.");
            }
        }
    }
}
