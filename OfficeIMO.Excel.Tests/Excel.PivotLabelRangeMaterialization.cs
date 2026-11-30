using DocumentFormat.OpenXml.Spreadsheet;
using System.Globalization;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Theory]
        [InlineData("greater", "A4:B8", 5, 150d)]
        [InlineData("greater-equal", "A4:B9", 6, 180d)]
        [InlineData("less", "A4:B7", 4, 30d)]
        [InlineData("less-equal", "A4:B8", 5, 60d)]
        [InlineData("between", "A4:B9", 6, 140d)]
        [InlineData("not-between", "A4:B7", 4, 70d)]
        public void Test_PivotLabelRange_ImportedViewAndLookupMatchExcel(
            string kind, string range, int rows, double total) {
            string file = $"pivot-label-range-{kind}-conformance.xlsx";
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus", file);
            string output = Path.Combine(_directoryWithFiles, "Materialized." + file);
            using var oracle = ExcelDocumentReader.Open(path);
            var expectedView = oracle.GetSheet("Grouped").ReadRange(range);
            var expectedLookups = oracle.GetSheet("Lookups").ReadRange("B1:B7");
            AssertPivotLookupOracleValue(total, expectedLookups[0, 0]);
            using (var document = ExcelDocument.Load(path)) {
                var grouped = document.GetSheet("Grouped");
                Assert.Equal(total, grouped.GetPivotData("LabelPivot", "Metric").Value);
                var result = grouped.MaterializePivotTable("LabelPivot");
                Assert.Equal(range, result.OutputRange);
                Assert.True(result.Mutation.PackageIsValid,
                    string.Join(Environment.NewLine, result.Mutation.Diagnostics.Select(diagnostic => diagnostic.Message)));
                var lookups = document.GetSheet("Lookups");
                lookups.ClearCachedFormulaResults();
                Assert.Equal(7, lookups.RecalculateSupportedFormulas());
                document.Save(output);
            }
            using var reopened = ExcelDocumentReader.Open(output);
            var actualView = reopened.GetSheet("Grouped").ReadRange(range);
            for (int row = 0; row < rows; row++)
                for (int column = 0; column < 2; column++)
                    AssertPivotLookupOracleValue(expectedView[row, column], actualView[row, column]);
            var actualLookups = reopened.GetSheet("Lookups").ReadRange("B1:B7");
            for (int row = 0; row < 7; row++)
                AssertPivotLookupOracleValue(expectedLookups[row, 0], actualLookups[row, 0]);
        }

        [Theory]
        [InlineData("greater", 150d)]
        [InlineData("greater-equal", 180d)]
        [InlineData("less", 30d)]
        [InlineData("less-equal", 60d)]
        [InlineData("between", 140d)]
        [InlineData("not-between", 70d)]
        public void Test_PivotLabelRange_TemplateFreePublicApi(string kind, double total)
        {
            string output = Path.Combine(_directoryWithFiles, $"Filter.label-range-{kind}.Authored.xlsx");
            using (var document = ExcelDocument.Create())
            {
                var source = document.AddSheet("Source");
                source.Cell(1, 1).SetValue("Region");
                source.Cell(1, 2).SetValue("Sales");
                var entries = new[]
                {
                    ("Alpha", 10d),
                    ("Bravo", 20d),
                    ("charlie", 30d),
                    ("Delta", 40d),
                    ("Echo", 50d),
                    ("Foxtrot", 60d)
                };
                for (int index = 0; index < entries.Length; index++)
                {
                    source.Cell(index + 2, 1).SetValue(entries[index].Item1);
                    source.Cell(index + 2, 2).SetValue(entries[index].Item2);
                }

                ExcelPivotFilter filter = kind switch
                {
                    "greater" => ExcelPivotFilter.LabelGreaterThan("Region", "Charlie"),
                    "greater-equal" => ExcelPivotFilter.LabelGreaterThanOrEqual("Region", "Charlie"),
                    "less" => ExcelPivotFilter.LabelLessThan("Region", "Charlie"),
                    "less-equal" => ExcelPivotFilter.LabelLessThanOrEqual("Region", "Charlie"),
                    "between" => ExcelPivotFilter.LabelBetween("Region", "Bravo", "Echo"),
                    "not-between" => ExcelPivotFilter.LabelNotBetween("Region", "Bravo", "Echo"),
                    _ => throw new ArgumentOutOfRangeException(nameof(kind))};
                {
                    var pivotOptions1 = new ExcelPivotTableOptions();
                    pivotOptions1.RowFields.Add("Region");
                    pivotOptions1.DataFields.Add(new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, displayName: "Metric"));
                    pivotOptions1.Layout = ExcelPivotLayout.Tabular;
                    pivotOptions1.PivotFilters.Add(filter);
                    pivotOptions1.Name = "FilteredPivot";
                    source.AddPivotTable("A1:B7", "D4", pivotOptions1);
                }

                var result = source.MaterializePivotTable("FilteredPivot");
                Assert.True(result.Mutation.PackageIsValid, string.Join(Environment.NewLine, result.Mutation.Diagnostics.Select(diagnostic => diagnostic.Message)));
                Assert.Equal(total, source.GetPivotData("FilteredPivot", "Metric").Value);
                document.Save(output);
            }

            using var reopened = ExcelDocument.Load(output);
            Assert.Empty(reopened.ValidateOpenXml());
            Assert.Equal(total, reopened.GetSheet("Source").GetPivotData("FilteredPivot", "Metric").Value);
        }

        [Fact]
        public void Test_PivotLabelRange_RejectsMismatchedSavedPredicateBeforeWriting() {
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus",
                "pivot-label-range-between-conformance.xlsx");
            using var document = ExcelDocument.Load(path);
            var grouped = document.GetSheet("Grouped");
            var part = grouped.WorksheetPart.PivotTableParts.Single();
            var pivot = part.PivotTableDefinition!;
            pivot.PivotFilters!.Elements<PivotFilter>().Single().AutoFilter!
                .Elements<FilterColumn>().Single().GetFirstChild<CustomFilters>()!.And = false;
            CommitPivotFixture(pivot);
            string beforeView = grouped.WorksheetPart.Worksheet.OuterXml;
            byte[] beforePivot = ReadPivotFixtureBytes(part);
            Assert.Throws<NotSupportedException>(() => grouped.MaterializePivotTable("LabelPivot"));
            Assert.Equal(beforeView, grouped.WorksheetPart.Worksheet.OuterXml);
            Assert.Equal(beforePivot, ReadPivotFixtureBytes(part));
        }

        [Fact]
        public void Test_PivotLabelRange_RejectsUnqualifiedExcelCollation() {
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus",
                "pivot-label-range-collation-conformance.xlsx");
            using var document = ExcelDocument.Load(path);
            var grouped = document.GetSheet("Grouped");
            var pivot = grouped.WorksheetPart.PivotTableParts.Single().PivotTableDefinition!;
            Assert.Equal(346d, grouped.GetPivotData("LabelPivot", "Metric").Value);
            string beforeView = grouped.WorksheetPart.Worksheet.OuterXml;
            string beforePivot = pivot.OuterXml;
            var error = Assert.Throws<NotSupportedException>(() => grouped.MaterializePivotTable("LabelPivot"));
            Assert.Contains("localized text ordering", error.Message);
            Assert.Equal(beforeView, grouped.WorksheetPart.Worksheet.OuterXml);
            Assert.Equal(beforePivot, pivot.OuterXml);
        }

        [Theory]
        [InlineData("cs-CZ", 30d)]
        [InlineData("en-US", 20d)]
        public void Test_PivotLabelRange_UsesCurrentCultureForAsciiDigraphOrdering(string cultureName, double total)
        {
            CultureInfo original = CultureInfo.CurrentCulture;
            try
            {
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName);
                using var document = ExcelDocument.Create();
                var source = document.AddSheet("Source");
                source.Cell(1, 1).SetValue("Region");
                source.Cell(1, 2).SetValue("Sales");
                source.Cell(2, 1).SetValue("Ch");
                source.Cell(2, 2).SetValue(10d);
                source.Cell(3, 1).SetValue("Echo");
                source.Cell(3, 2).SetValue(20d);
                {
                    var pivotOptions2 = new ExcelPivotTableOptions();
                    pivotOptions2.RowFields.Add("Region");
                    pivotOptions2.DataFields.Add(new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, displayName: "Metric"));
                    pivotOptions2.Layout = ExcelPivotLayout.Tabular;
                    pivotOptions2.PivotFilters.Add(ExcelPivotFilter.LabelGreaterThan("Region", "D"));
                    pivotOptions2.Name = "FilteredPivot";
                    source.AddPivotTable("A1:B3", "D4", pivotOptions2);
                }

                Assert.True(source.MaterializePivotTable("FilteredPivot").Mutation.PackageIsValid);
                Assert.Equal(total, source.GetPivotData("FilteredPivot", "Metric").Value);
            }
            finally
            {
                CultureInfo.CurrentCulture = original;
            }
        }
    }
}