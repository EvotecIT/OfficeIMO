using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void FormulaEvaluator_DepreciationMatchesExcelTypedCaches() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "depreciation.xlsx");
            string output = Path.Combine(_directoryWithFiles, "Depreciation.xlsx");

            using var native = SpreadsheetDocument.Open(source, false);
            var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellReference!.Value!.StartsWith("C", StringComparison.Ordinal) && cell.CellFormula != null)
                .ToArray();
            Assert.Equal(55, expected.Length);

            using (var document = ExcelDocument.Create()) {
                var sheet = document.AddSheet("Depreciation");
                sheet.Cell(1, 1).Value(2400);
                sheet.Cell(2, 1).Value(300);
                sheet.Cell(3, 1).Value(10);
                sheet.Cell(5, 1).Formula("NA()");
                foreach (Cell cell in expected) {
                    var (row, column) = ExcelA1.ParseCellRef(cell.CellReference!.Value!);
                    sheet.Cell(row, column).Formula(cell.CellFormula!.Text);
                }
                Assert.Equal(expected.Length + 1, document.Calculate());
                document.Save(output);
            }

            using var saved = SpreadsheetDocument.Open(output, false);
            var actual = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellFormula != null)
                .ToDictionary(cell => cell.CellReference!.Value!);
            foreach (Cell cell in expected) {
                Assert.True(actual.TryGetValue(cell.CellReference!.Value!, out Cell? result), $"Missing {cell.CellReference!.Value}.");
                var excelCache = LookupOracleCache(native, cell);
                var actualCache = LookupOracleCache(saved, result!);
                Assert.True(excelCache.Kind == actualCache.Kind && EquivalentFormulaCache(excelCache.Value, actualCache.Value),
                    $"{cell.CellReference!.Value}: Excel={excelCache}, OfficeIMO={actualCache}.");
            }
        }
    }
}
