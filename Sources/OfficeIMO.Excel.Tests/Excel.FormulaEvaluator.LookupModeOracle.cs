using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void FormulaEvaluator_LookupModeCoercionMatchesExcelTypedCaches() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "lookup-modes.xlsx");
            string output = Path.Combine(_directoryWithFiles, "LookupModeOracle.xlsx");
            using var native = SpreadsheetDocument.Open(source, false);
            var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellReference!.Value!.StartsWith("E", StringComparison.Ordinal) && cell.CellFormula != null)
                .ToArray();
            Assert.Equal(38, expected.Length);

            using (var document = ExcelDocument.Create()) {
                var sheet = document.AddSheet("LookupModes");
                int[] keys = { 1, 2, 2, 4, 4 };
                for (int i = 0; i < keys.Length; i++) {
                    sheet.Cell(i + 1, 1).Value(keys[i]);
                    sheet.Cell(i + 1, 2).Value((i + 1) * 10);
                }
                foreach (Cell cell in expected) {
                    var (row, column) = ExcelA1.ParseCellRef(cell.CellReference!.Value!);
                    sheet.Cell(row, column).Formula(cell.CellFormula!.Text);
                }
                Assert.Equal(expected.Length, document.Calculate());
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
                Assert.Equal(excelCache, actualCache);
            }
        }
    }
}
