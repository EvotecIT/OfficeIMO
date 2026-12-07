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

        [Fact]
        public void FormulaEvaluator_IterationMeasuresCrossSheetDependents() {
            using var workbook = ExcelDocument.Load(GetIterationFixture("manual-b1-limit8-source"));
            var source = workbook.Sheets.Single();
            var dependent = workbook.AddSheet("Dependent");
            source.Cell("B1").Value(0);
            source.Cell("C1").Value(8);
            dependent.Cell("A1").Value(0).Formula("Sheet1!A1*2");

            workbook.Calculate();

            Assert.Equal(6d, source.Cell("A1").GetValue<double>());
            Assert.Equal(12d, dependent.Cell("A1").GetValue<double>());
        }

        [Fact]
        public void FormulaEvaluator_IterationReadsAnAlreadyPlannedSpillChild() {
            using var workbook = ExcelDocument.Load(GetIterationFixture("manual-b1-limit8-source"));
            var sheet = workbook.Sheets.Single();
            sheet.Cell("A1").Value(0).Formula("(A1+1)/2");
            sheet.Cell("B1").Value(0).Formula("A1+D2");
            sheet.SetDynamicArrayFormula("D1", "SEQUENCE(2)");

            workbook.Calculate();

            Assert.Equal(0.5d, sheet.Cell("A1").GetValue<double>());
            Assert.Equal(2.5d, sheet.Cell("B1").GetValue<double>());
        }

        [Fact]
        public void FormulaEvaluator_IterationDoesNotKeepPreviewValuesFromIndirectDependencies() {
            using var workbook = ExcelDocument.Load(GetIterationFixture("manual-b1-limit8-source"));
            var sheet = workbook.Sheets.Single();
            sheet.Cell("A1").Value(0).Formula("A1+1");
            sheet.Cell("B1").Value(0).Formula("INDIRECT(\"A1\")");
            sheet.Cell("C1").Value(0).Formula("A1*10+B1");

            workbook.Calculate();

            Assert.Equal(2d, sheet.Cell("A1").GetValue<double>());
            Assert.Equal(2d, sheet.Cell("B1").GetValue<double>());
            Assert.Equal(22d, sheet.Cell("C1").GetValue<double>());
        }

        private static string GetIterationFixture(string name) => Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
            "Documents", "ExcelFormulaCorpus", $"iteration-{name}.xlsx");
    }
}
