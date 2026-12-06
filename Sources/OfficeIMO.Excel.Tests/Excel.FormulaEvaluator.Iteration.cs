using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("half-manual-calculate-source", "half-manual-calculate-expected", 32, 2)]
        [InlineData("half-manual-dirty-zero-source", "half-reopen-dirty-zero-expected", null, 2)]
        [InlineData("half-auto-count1-freeze-source", "half-auto-count1-freeze-expected", 16, 2)]
        [InlineData("manual-a1-limit4-source", "manual-a1-limit4-expected", 8, 1)]
        [InlineData("manual-a1-limit4p25-source", "manual-a1-limit4p25-expected", 8, 1)]
        [InlineData("manual-b1-limit8-source", "manual-b1-limit8-expected", 8, 2)]
        [InlineData("manual-b1-limit8p25-source", "manual-b1-limit8p25-expected", 8, 2)]
        [InlineData("manual-b1-defaults-source", "manual-b1-defaults-expected", 16, 2)]
        [InlineData("manual-sum-limit4p25-source", "manual-sum-limit4p25-expected", 8, 1)]
        public void FormulaEvaluator_IterationMatchesExcelSavedCaches(string source, string expected, int? newInput, int formulaCount) {
            using var document = ExcelDocument.Load(GetIterationFixture(source));
            var sheet = document.Sheets.Single();
            if (newInput.HasValue) sheet.Cell(1, 3).Value(newInput.Value);
            Assert.Equal(formulaCount, document.Calculate());

            string output = Path.Combine(_directoryWithFiles, $"Iteration-{source}.xlsx");
            document.Save(output);
            using var oracle = ExcelDocumentReader.Open(GetIterationFixture(expected));
            using var actual = ExcelDocumentReader.Open(output);
            Assert.Equal(oracle.GetSheet("Sheet1").ReadRange("A1:C1").Cast<object?>().ToArray(),
                actual.GetSheet("Sheet1").ReadRange("A1:C1").Cast<object?>().ToArray());
        }

        private static string GetIterationFixture(string name) => Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
            "Documents", "ExcelFormulaCorpus", $"iteration-{name}.xlsx");
    }
}
