using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void FormulaEvaluator_TextConversionMatchesExcelTypedCaches() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "text-conversion.xlsx");
            string output = Path.Combine(_directoryWithFiles, "TextConversion.xlsx");
            using var native = SpreadsheetDocument.Open(source, false);
            var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellReference!.Value!.StartsWith("E", StringComparison.Ordinal) && cell.CellFormula != null)
                .ToArray();
            Assert.Equal(63, expected.Length);

            using (var document = ExcelDocument.Create()) {
                var sheet = document.AddSheet("TextConversion");
                sheet.Cell(1, 1).Value("seed");
                sheet.Cell(2, 1).Formula("TRUE()");
                sheet.Cell(3, 1).Formula("NA()");
                foreach (Cell cell in expected) {
                    var (row, column) = ExcelA1.ParseCellRef(cell.CellReference!.Value!);
                    sheet.Cell(row, column).Formula(cell.CellFormula!.Text.Replace("_xlfn.", string.Empty));
                }
                Assert.Equal(expected.Length + 2, document.Calculate());
                Assert.True(sheet.TryGetCachedFormulaValue(57, 5, out string? escapeBoundary));
                Assert.Equal("_x0041\u0001", escapeBoundary);
                document.Save(output);
            }

            using (var reopened = ExcelDocument.Load(output)) {
                Assert.True(reopened.Sheets.Single().TryGetCachedFormulaValue(57, 5, out string? escapeBoundary));
                Assert.Equal("_x0041\u0001", escapeBoundary);
            }

            using var saved = SpreadsheetDocument.Open(output, false);
            var actual = saved.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellFormula != null)
                .ToDictionary(cell => cell.CellReference!.Value!);
            foreach (Cell cell in expected) {
                Assert.True(actual.TryGetValue(cell.CellReference!.Value!, out Cell? result), $"Missing {cell.CellReference!.Value}.");
                Assert.Equal(cell.CellFormula!.Text, result!.CellFormula!.Text);
                // Excel's stored control sequence here is ambiguous. Its next
                // formula confirms that the first character is a literal underscore.
                if (cell.CellReference!.Value == "E57") continue;
                var excelCache = LookupOracleCache(native, cell);
                var actualCache = LookupOracleCache(saved, result!);
                bool matches = excelCache.Kind == actualCache.Kind
                    && (excelCache.Kind == CellValues.Number
                        ? MatchesExcelTextConversionNumber(excelCache.Value, actualCache.Value)
                        : string.Equals(excelCache.Value ?? string.Empty, actualCache.Value ?? string.Empty, StringComparison.Ordinal));
                Assert.True(matches, $"{cell.CellReference!.Value}: Excel={excelCache}; OfficeIMO={actualCache}.");
            }
        }

        private static bool MatchesExcelTextConversionNumber(string? expected, string? actual) {
            return double.TryParse(expected, NumberStyles.Float, CultureInfo.InvariantCulture, out double left)
                && double.TryParse(actual, NumberStyles.Float, CultureInfo.InvariantCulture, out double right)
                && Math.Abs(left - right) <= Math.Abs(left) * 2e-15;
        }
    }
}
