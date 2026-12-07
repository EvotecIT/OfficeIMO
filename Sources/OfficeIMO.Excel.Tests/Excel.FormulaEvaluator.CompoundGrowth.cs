using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void FormulaEvaluator_CompoundGrowthMatchesExcelTypedCaches() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "compound-growth.xlsx");
            string output = Path.Combine(_directoryWithFiles, "CompoundGrowth.xlsx");
            using var native = SpreadsheetDocument.Open(source, false);
            var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellReference!.Value!.StartsWith("E", StringComparison.Ordinal) && cell.CellFormula != null)
                .ToArray();
            Assert.Equal(111, expected.Length);
            using (var document = ExcelDocument.Create()) {
                var sheet = document.AddSheet("CompoundGrowth");
                sheet.Cell(1, 1).Value(0.1);
                sheet.Cell(3, 1).Value(0.2);
                sheet.Cell(4, 1).Value("bad");
                sheet.Cell(5, 1).Formula("TRUE()");
                sheet.Cell(6, 1).Formula("1/0");
                sheet.Cell(8, 1).Formula("\"0.25\"");
                sheet.Cell(9, 1).Formula("\"2\"");
                foreach (Cell cell in expected) {
                    var (row, column) = ExcelA1.ParseCellRef(cell.CellReference!.Value!);
                    string formula = cell.CellFormula!.Text.Replace("_xlfn.RRI(", "RRI(").Replace("_xlfn.PDURATION(", "PDURATION(");
                    sheet.Cell(row, column).Formula(formula);
                }
                CultureInfo previousCulture = CultureInfo.CurrentCulture;
                try {
                    CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("pl-PL");
                    Assert.Equal(expected.Length + 4, document.Calculate());
                } finally {
                    CultureInfo.CurrentCulture = previousCulture;
                }
                document.Save(output);
            }

            using var saved = SpreadsheetDocument.Open(output, false);
            var actual = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellFormula != null)
                .ToDictionary(cell => cell.CellReference!.Value!);
            foreach (Cell cell in expected) {
                Assert.True(actual.TryGetValue(cell.CellReference!.Value!, out Cell? result), $"Missing {cell.CellReference!.Value}.");
                Assert.Equal(cell.CellFormula!.Text, result!.CellFormula!.Text);
                var excelCache = LookupOracleCache(native, cell);
                var actualCache = LookupOracleCache(saved, result);
                bool matches = excelCache.Kind == actualCache.Kind && (excelCache.Kind == CellValues.Number
                        ? MatchesExcelGrowthValue(excelCache.Value, actualCache.Value)
                        : string.Equals(excelCache.Value, actualCache.Value, StringComparison.Ordinal));
                Assert.True(matches, $"{cell.CellReference!.Value}: Excel={excelCache}; OfficeIMO={actualCache}.");
            }
        }

        [Fact]
        public void FormulaEvaluator_CompoundGrowthPreservesCachesWhenInputsAreUnevaluated() {
            string path = Path.Combine(_directoryWithFiles, "StaleCompoundGrowth.xlsx");
            using (var document = ExcelDocument.Create()) {
                var sheet = document.AddSheet("CompoundGrowth");
                sheet.Cell(1, 2).Value(0.1);
                sheet.Cell(1, 1).Value(0.1);
                sheet.Cell(2, 1).Value("2");
                sheet.Cell(3, 1).Value(1d);
                for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Formula("UNREGISTERED(B1)");
                string[] formulas = {
                    "EFFECT(A1,4)", "RRI(A2,1,2)", "FVSCHEDULE(A1*100,{0.1})",
                    "IFERROR(PDURATION(A3,1,2),9)", "IFERROR(FVSCHEDULE(100,A3),9)"
                };
                for (int i = 0; i < formulas.Length; i++) {
                    sheet.Cell(i + 1, 5).Value(42d);
                    sheet.Cell(i + 1, 5).Formula(formulas[i]);
                }
                sheet.SetArrayFormula("E6:E6", "SEQUENCE(1,1,A3)");
                document.Save(path);
            }

            using (var package = SpreadsheetDocument.Open(path, true)) {
                var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                var cachedError = worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "A3");
                cachedError.DataType = CellValues.Error;
                cachedError.CellValue = new CellValue("#DIV/0!");
                var sequence = worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "E6");
                sequence.DataType = CellValues.Number;
                sequence.CellValue = new CellValue("42");
                worksheet.Save();
            }

            using var reopened = ExcelDocument.Load(path);
            var active = reopened.Sheets.Single();
            active.Cell(1, 2).Value(0.2);
            Assert.Equal(0, reopened.Calculate());
            for (int row = 1; row <= 6; row++) {
                Assert.True(active.TryGetCachedFormulaValue(row, 5, out string? cache));
                Assert.Equal("42", cache);
            }
        }

        private static bool MatchesExcelGrowthValue(string? expected, string? actual) =>
            double.TryParse(expected, NumberStyles.Float, CultureInfo.InvariantCulture, out double left)
            && double.TryParse(actual, NumberStyles.Float, CultureInfo.InvariantCulture, out double right)
            && Math.Abs(left - right) <= Math.Abs(left) * 2e-13;
    }
}
