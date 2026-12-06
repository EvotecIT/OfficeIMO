using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void FormulaEvaluator_StatisticalCompatibilityMatchesExcelTypedCaches() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "statistics-compatibility.xlsx");
            string output = Path.Combine(_directoryWithFiles, "StatisticalCompatibility.xlsx");

            using var native = SpreadsheetDocument.Open(source, false);
            var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellReference!.Value!.StartsWith("E", StringComparison.Ordinal) && cell.CellFormula != null)
                .ToArray();
            Assert.Equal(56, expected.Length);

            using (var document = ExcelDocument.Create()) {
                var sheet = document.AddSheet("Statistics");
                int[] inputs = { 1, 2, 2, 9 };
                for (int i = 0; i < inputs.Length; i++) {
                    sheet.Cell(i + 1, 1).Value(inputs[i]);
                    sheet.Cell(i + 1, 2).Value((i + 1) * 10);
                }
                sheet.Cell(6, 1).Value("skip");
                sheet.Cell(7, 1).Formula("TRUE()");
                sheet.Cell(8, 1).Formula("NA()");
                sheet.Cell(1, 3).Value(10);
                sheet.Cell(2, 3).Formula("1/0");
                sheet.Cell(3, 3).Value(30);
                foreach (Cell cell in expected) {
                    var (row, column) = ExcelA1.ParseCellRef(cell.CellReference!.Value!);
                    sheet.Cell(row, column).Formula(cell.CellFormula!.Text);
                }
                Assert.Equal(expected.Length + 3, document.Calculate());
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
                bool matches = excelCache.Kind == actualCache.Kind
                    && (excelCache.Kind == CellValues.Number
                        ? MatchesExcelCompatibilityStatistic(excelCache.Value, actualCache.Value)
                        : string.Equals(excelCache.Value, actualCache.Value, StringComparison.Ordinal));
                Assert.True(matches,
                    $"{cell.CellReference!.Value}: Excel={excelCache}, OfficeIMO={actualCache}.");
            }
        }
        [Theory]
        [InlineData("VAR(OFFSET(A1,-1,0),UNKNOWN())")]
        [InlineData("VAR(NA(),UNKNOWN())")]
        [InlineData("RANK(NA(),UNKNOWN())")]
        [InlineData("PERCENTRANK(A1:A1,NA(),UNKNOWN())")]
        [InlineData("FORECAST(NA(),A1:A1,UNKNOWN())")]
        [InlineData("VARP()")]
        [InlineData("STDEVP()")]
        public void FormulaEvaluator_StatisticalCompatibilityRejectsUnqualifiedArguments(string formula) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Statistics");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(1, 3).Value(42d);
            sheet.Cell(1, 3).Formula($"IFERROR({formula},99)");
            Assert.Equal(0, document.Calculate());
            Assert.True(sheet.TryGetCachedFormulaValue(1, 3, out string? cache));
            Assert.Equal("42", cache);
        }

        [Fact]
        public void FormulaEvaluator_StatisticalCompatibilityMatchesExcelVarianceUnderflow() {
            const string sheetName = "Statistical Underflow";
            const string range = "A1:B20";
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus",
                "comparison-indices-and-underflow.xlsx");
            string output = Path.Combine(_directoryWithFiles, "VarianceUnderflow.xlsx");
            using (var document = ExcelDocument.Load(source)) {
                document.ClearCachedFormulaResults();
                document.Calculate();
                document.Save(output);
            }

            using var native = ExcelDocumentReader.Open(source);
            using var actual = ExcelDocumentReader.Open(output);
            var expectedValues = native.GetSheet(sheetName).ReadRange(range).Cast<object?>().ToArray();
            var actualValues = actual.GetSheet(sheetName).ReadRange(range).Cast<object?>().ToArray();
            for (int index = 0; index < expectedValues.Length; index++) {
                double expected = Assert.IsType<double>(expectedValues[index]);
                double value = Assert.IsType<double>(actualValues[index]);
                Assert.True(Math.Abs(expected - value) <= Math.Abs(expected) * 1e-14,
                    $"Cell at offset {index}: Excel={expected:R}, OfficeIMO={value:R}.");
            }
        }

        [Fact]
        public void FormulaEvaluator_StatisticalCompatibilityMatchesExcelPercentRankLimits() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus",
                "percentrank-boundaries.xlsx");
            string output = Path.Combine(_directoryWithFiles, "PercentRankBoundaries.xlsx");
            using (var document = ExcelDocument.Load(source)) {
                document.ClearCachedFormulaResults();
                document.Calculate();
                document.Save(output);
            }

            using var native = SpreadsheetDocument.Open(source, false);
            using var calculated = SpreadsheetDocument.Open(output, false);
            var expected = native.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .Where(cell => cell.CellFormula?.Text.StartsWith("PERCENTRANK(", StringComparison.Ordinal) == true).ToArray();
            var actual = calculated.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
                .ToDictionary(cell => cell.CellReference!.Value!);
            Assert.Equal(38, expected.Length);
            foreach (Cell cell in expected) {
                string address = cell.CellReference!.Value!;
                var nativeCache = LookupOracleCache(native, cell);
                var result = LookupOracleCache(calculated, actual[address]);
                Assert.Equal(nativeCache.Kind, result.Kind);
                Assert.True(nativeCache.Kind == CellValues.Number
                    ? MatchesExcelCompatibilityStatistic(nativeCache.Value, result.Value)
                    : nativeCache.Value == result.Value, $"{address}: Excel={nativeCache}, OfficeIMO={result}.");
            }
        }

        private static bool MatchesExcelCompatibilityStatistic(string? expected, string? actual) =>
            double.TryParse(expected, NumberStyles.Float, CultureInfo.InvariantCulture, out double left)
            && double.TryParse(actual, NumberStyles.Float, CultureInfo.InvariantCulture, out double right)
            && Math.Abs(left - right) <= Math.Abs(left) * 1e-14;
    }
}
