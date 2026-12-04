using OfficeIMO.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Security.Cryptography;
using System.Text.Json;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Theory]
        [InlineData("contains-comma", "A4:B7", 4, 4, 50d)]
        [InlineData("equals-grouped", "A4:B6", 3, 4, 20d)]
        [InlineData("not-equals-grouped", "A4:B7", 4, 4, 40d)]
        [InlineData("general-contains-one", "A4:B7", 4, 4, 30d)]
        [InlineData("midpoint-positive", "A4:B6", 3, 3, 10d)]
        [InlineData("midpoint-negative", "A4:B6", 3, 3, 10d)]
        [InlineData("decimal-two", "A4:B6", 3, 3, 10d)]
        [InlineData("percent-one", "A4:B6", 3, 3, 10d)]
        [InlineData("decimal-midpoint", "A4:B6", 3, 3, 10d)]
        [InlineData("decimal-three", "A4:B6", 3, 4, 10d)]
        [InlineData("grouped-three-decimal", "A4:B6", 3, 4, 10d)]
        [InlineData("range-general-greater", "A4:B6", 3, 5, 40d)]
        [InlineData("range-general-greater-equal", "A4:B7", 4, 5, 60d)]
        [InlineData("range-general-less", "A4:B7", 4, 5, 40d)]
        [InlineData("range-general-less-equal", "A4:B8", 5, 5, 60d)]
        [InlineData("range-general-not-between", "A4:B6", 3, 5, 40d)]
        [InlineData("range-grouped-between", "A4:B8", 5, 6, 90d)]
        [InlineData("range-decimal-greater", "A4:B9", 6, 6, 120d)]
        [InlineData("range-signed-greater", "A4:B7", 4, 7, 70d)]
        [InlineData("range-signed-less", "A4:B8", 5, 7, 120d)]
        [InlineData("range-signed-greater-positive", "A4:B8", 5, 7, 90d)]
        [InlineData("range-signed-between", "A4:B9", 6, 7, 140d)]
        [InlineData("range-signed-not-between", "A4:B7", 4, 7, 70d)]
        [InlineData("currency-positive", "A4:B6", 3, 3, 10d)]
        [InlineData("currency-negative", "A4:B6", 3, 3, 10d)]
        [InlineData("grouped-two-decimal", "A4:B6", 3, 3, 10d)]
        [InlineData("percent-two-decimal", "A4:B6", 3, 3, 10d)]
        [InlineData("currency-zero-decimal", "A4:B6", 3, 3, 10d)]
        [InlineData("parenthesized-negative", "A4:B6", 3, 3, 10d)]
        [InlineData("duplicate-caption-unfiltered", "A4:B8", 5, 4, 60d)]
        [InlineData("duplicate-caption-equals", "A4:B7", 4, 4, 30d)]
        public void Test_PivotFormattedNumericLabel_ImportedViewAndLookupMatchExcel(
            string kind, string range, int rows, int lookupRows, double total) {
            string file = $"pivot-label-number-{kind}-conformance.xlsx";
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus", file);
            using (var provenance = JsonDocument.Parse(File.ReadAllText(Path.ChangeExtension(path, "provenance.json")))) {
                using var sha = SHA256.Create();
                using var stream = File.OpenRead(path);
                string actualHash = BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "").ToLowerInvariant();
                Assert.Equal(provenance.RootElement.GetProperty("sha256").GetString(), actualHash);
            }
            string output = Path.Combine(_directoryWithFiles, "Materialized." + file);
            using var oracle = ExcelDocumentReader.Open(path);
            var expectedView = oracle.GetSheet("Grouped").ReadRange(range);
            string lookupRange = $"B1:B{lookupRows}";
            var expectedLookups = oracle.GetSheet("Lookups").ReadRange(lookupRange);
            AssertPivotLookupOracleValue(total, expectedLookups[0, 0]);
            using (var document = ExcelDocument.Load(path)) {
                var grouped = document.GetSheet("Grouped");
                var result = grouped.MaterializePivotTable("LabelPivot");
                Assert.Equal(range, result.OutputRange);
                Assert.True(result.Mutation.PackageIsValid,
                    string.Join(Environment.NewLine, result.Mutation.Diagnostics.Select(d => d.Message)));
                if (NumericLabelFormat(kind) is string format)
                    Assert.Equal(kind.StartsWith("currency-", StringComparison.Ordinal) ? "\\" + format
                            : kind == "parenthesized-negative" ? "#,##0.00;\\(#,##0.00\\)" : format,
                        grouped.Cell(5, 1).GetStyle().NumberFormatCode);
                if (kind.StartsWith("duplicate-caption-", StringComparison.Ordinal))
                    Assert.Equal("0.0", grouped.Cell(6, 1).GetStyle().NumberFormatCode);
                var lookups = document.GetSheet("Lookups");
                lookups.ClearCachedFormulaResults();
                Assert.Equal(lookupRows, lookups.RecalculateSupportedFormulas());
                document.Save(output);
            }
            using var reopened = ExcelDocumentReader.Open(output);
            var actualView = reopened.GetSheet("Grouped").ReadRange(range);
            for (int row = 0; row < rows; row++)
                for (int column = 0; column < 2; column++)
                    AssertPivotLookupOracleValue(expectedView[row, column], actualView[row, column]);
            var actualLookups = reopened.GetSheet("Lookups").ReadRange(lookupRange);
            for (int row = 0; row < lookupRows; row++)
                AssertPivotLookupOracleValue(expectedLookups[row, 0], actualLookups[row, 0]);
        }

        [Theory]
        [InlineData("contains-comma", 50d)]
        [InlineData("equals-grouped", 20d)]
        [InlineData("not-equals-grouped", 40d)]
        [InlineData("general-contains-one", 30d)]
        [InlineData("midpoint-positive", 10d)]
        [InlineData("midpoint-negative", 10d)]
        [InlineData("decimal-two", 10d)]
        [InlineData("percent-one", 10d)]
        [InlineData("decimal-midpoint", 10d)]
        [InlineData("decimal-three", 10d)]
        [InlineData("grouped-three-decimal", 10d)]
        [InlineData("range-general-greater", 40d)]
        [InlineData("range-general-greater-equal", 60d)]
        [InlineData("range-general-less", 40d)]
        [InlineData("range-general-less-equal", 60d)]
        [InlineData("range-general-not-between", 40d)]
        [InlineData("range-grouped-between", 90d)]
        [InlineData("range-decimal-greater", 120d)]
        [InlineData("range-signed-greater", 70d)]
        [InlineData("range-signed-less", 120d)]
        [InlineData("range-signed-greater-positive", 90d)]
        [InlineData("range-signed-between", 140d)]
        [InlineData("range-signed-not-between", 70d)]
        [InlineData("currency-positive", 10d)]
        [InlineData("currency-negative", 10d)]
        [InlineData("grouped-two-decimal", 10d)]
        [InlineData("percent-two-decimal", 10d)]
        [InlineData("currency-zero-decimal", 10d)]
        [InlineData("parenthesized-negative", 10d)]
        public void Test_PivotFormattedNumericLabel_TemplateFreePublicApi(string kind, double total)
        {
            string output = Path.Combine(_directoryWithFiles, $"Filter.label-number-{kind}.Authored.xlsx");
            ExcelPivotFilter filter = kind switch
            {
                "contains-comma" => ExcelPivotFilter.LabelContains("Item", ","),
                "equals-grouped" => ExcelPivotFilter.LabelEquals("Item", "1,000"),
                "general-contains-one" => ExcelPivotFilter.LabelContains("Item", "1"),
                "midpoint-positive" => ExcelPivotFilter.LabelEquals("Item", "3"),
                "midpoint-negative" => ExcelPivotFilter.LabelEquals("Item", "-3"),
                "decimal-two" => ExcelPivotFilter.LabelEquals("Item", "1.20"),
                "percent-one" => ExcelPivotFilter.LabelEquals("Item", "12.5%"),
                "decimal-midpoint" => ExcelPivotFilter.LabelEquals("Item", "1.3"),
                "decimal-three" => ExcelPivotFilter.LabelEquals("Item", "1.234"),
                "grouped-three-decimal" => ExcelPivotFilter.LabelEquals("Item", "1,234.567"),
                "range-general-greater" => ExcelPivotFilter.LabelGreaterThan("Item", "2"),
                "range-general-greater-equal" => ExcelPivotFilter.LabelGreaterThanOrEqual("Item", "2"),
                "range-general-less" => ExcelPivotFilter.LabelLessThan("Item", "2"),
                "range-general-less-equal" => ExcelPivotFilter.LabelLessThanOrEqual("Item", "2"),
                "range-general-not-between" => ExcelPivotFilter.LabelNotBetween("Item", "1", "2"),
                "range-grouped-between" => ExcelPivotFilter.LabelBetween("Item", "1,000", "2,000"),
                "range-decimal-greater" => ExcelPivotFilter.LabelGreaterThan("Item", "1.20"),
                "range-signed-greater" => ExcelPivotFilter.LabelGreaterThan("Item", "-2"),
                "range-signed-less" => ExcelPivotFilter.LabelLessThan("Item", "-2"),
                "range-signed-greater-positive" => ExcelPivotFilter.LabelGreaterThan("Item", "2"),
                "range-signed-between" => ExcelPivotFilter.LabelBetween("Item", "1", "-2"),
                "range-signed-not-between" => ExcelPivotFilter.LabelNotBetween("Item", "1", "-2"),
                "currency-positive" => ExcelPivotFilter.LabelEquals("Item", "$1,000.00"),
                "currency-negative" => ExcelPivotFilter.LabelEquals("Item", "-$1,000.00"),
                "grouped-two-decimal" => ExcelPivotFilter.LabelEquals("Item", "1,234.50"),
                "percent-two-decimal" => ExcelPivotFilter.LabelEquals("Item", "12.50%"),
                "currency-zero-decimal" => ExcelPivotFilter.LabelEquals("Item", "$1,235"),
                "parenthesized-negative" => ExcelPivotFilter.LabelEquals("Item", "(1,234.50)"),
                _ => ExcelPivotFilter.LabelNotEquals("Item", "1,000")};
            using (var document = ExcelDocument.Create())
            {
                var source = document.AddSheet("Source");
                source.Cell(1, 1).SetValue("Item");
                source.Cell(1, 2).SetValue("Sales");
                double[] keys = kind == "midpoint-positive" ? new[]
                {
                    2.5d,
                    4.5d
                }

                : kind == "midpoint-negative" ? new[]
                {
                    -2.5d,
                    4.5d
                }

                : kind == "decimal-two" ? new[]
                {
                    1.2d,
                    2.3d
                }

                : kind == "percent-one" ? new[]
                {
                    0.125d,
                    0.25d
                }

                : kind == "decimal-midpoint" ? new[]
                {
                    1.25d,
                    2.25d
                }

                : kind == "decimal-three" ? new[]
                {
                    1.2344d,
                    1.2346d,
                    2.5d
                }

                : kind == "grouped-three-decimal" ? new[]
                {
                    1234.5674d,
                    1234.5676d,
                    2000d
                }

                : kind.StartsWith("range-general-", StringComparison.Ordinal) ? new[]
                {
                    1d,
                    2d,
                    10d,
                    20d
                }

                : kind == "range-grouped-between" ? new[]
                {
                    900d,
                    1000d,
                    1500d,
                    2000d,
                    3000d
                }

                : kind == "range-decimal-greater" ? new[]
                {
                    -2.5d,
                    -1.25d,
                    1.2d,
                    1.25d,
                    2.3d
                }

                : kind.StartsWith("range-signed-", StringComparison.Ordinal) ? new[]
                {
                    -20d,
                    -2d,
                    -1d,
                    1d,
                    2d,
                    20d
                }

                : kind == "currency-positive" ? new[]
                {
                    1000d,
                    2000d
                }

                : kind == "currency-negative" ? new[]
                {
                    -1000d,
                    2000d
                }

                : kind == "grouped-two-decimal" ? new[]
                {
                    1234.5d,
                    2000d
                }

                : kind == "percent-two-decimal" ? new[]
                {
                    0.125d,
                    0.25d
                }

                : kind == "currency-zero-decimal" ? new[]
                {
                    1234.5d,
                    2000d
                }

                : kind == "parenthesized-negative" ? new[]
                {
                    -1234.5d,
                    2000d
                }

                : new[]
                {
                    10d,
                    1000d,
                    2000d
                };
                for (int index = 0; index < keys.Length; index++)
                {
                    source.Cell(index + 2, 1).SetValue(keys[index]);
                    source.Cell(index + 2, 2).SetValue(10 * (index + 1));
                }

                var builder = new ExcelPivotTableOptions();
                builder.RowFields.Add("Item");
                builder.DataFields.Add(new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, displayName: "Metric"));
                if (NumericLabelFormat(kind)is string fieldFormat)
                {
                    builder.FieldOptions.Add(new ExcelPivotFieldOptions("Item", numberFormat: fieldFormat));
                }

                {
                    builder.Layout = ExcelPivotLayout.Tabular;
                    builder.PivotFilters.Add(filter);
                    builder.Name = "FilteredPivot";
                    source.AddPivotTable($"A1:B{keys.Length + 1}", "D4", builder);
                }

                var result = source.MaterializePivotTable("FilteredPivot");
                Assert.True(result.Mutation.PackageIsValid, string.Join(Environment.NewLine, result.Mutation.Diagnostics.Select(d => d.Message)));
                Assert.Equal(total, source.GetPivotData("FilteredPivot", "Metric").Value);
                if (NumericLabelFormat(kind)is string outputFormat)
                    Assert.Equal(outputFormat, source.Cell(5, 4).GetStyle().NumberFormatCode);
                var pivot = source.SdkWorksheetPart().PivotTableParts.Single().PivotTableDefinition!;
                Assert.False(pivot.PivotFields!.Elements<PivotField>().First().ShowAll!.Value);
                if (kind is "equals-grouped" or "midpoint-positive" or "midpoint-negative" or "decimal-two" or "percent-one" or "decimal-midpoint" or "decimal-three" or "grouped-three-decimal" or "currency-positive" or "currency-negative" or "grouped-two-decimal" or "percent-two-decimal" or "currency-zero-decimal" or "parenthesized-negative")
                {
                    var column = pivot.PivotFilters!.Elements<PivotFilter>().Single().AutoFilter!.Elements<FilterColumn>().Single();
                    Assert.Null(column.GetFirstChild<CustomFilters>());
                    Assert.Equal(filter.Value1, Assert.Single(column.GetFirstChild<Filters>()!.Elements<Filter>()).Val!.Value);
                }

                document.Save(output);
            }

            using var reopened = ExcelDocument.Load(output);
            Assert.Empty(reopened.ValidateOpenXml());
            Assert.Equal(total, reopened.GetSheet("Source").GetPivotData("FilteredPivot", "Metric").Value);
            if (NumericLabelFormat(kind)is string savedFormat)
                Assert.Equal(savedFormat, reopened.GetSheet("Source").Cell(5, 4).GetStyle().NumberFormatCode);
        }

        private static string? NumericLabelFormat(string kind) => kind switch {
            "general-contains-one" or "range-general-greater" or "range-general-greater-equal"
                or "range-general-less" or "range-general-less-equal" or "range-general-not-between"
                or "range-signed-greater" or "range-signed-less" or "range-signed-greater-positive"
                or "range-signed-between" or "range-signed-not-between" => null,
            "decimal-two" or "range-decimal-greater" => "0.00",
            "percent-one" => "0.0%",
            "decimal-midpoint" => "0.0",
            "decimal-three" => "0.000",
            "grouped-three-decimal" => "#,##0.000",
            "currency-positive" or "currency-negative" => "$#,##0.00",
            "grouped-two-decimal" => "#,##0.00",
            "percent-two-decimal" => "0.00%",
            "currency-zero-decimal" => "$#,##0",
            "parenthesized-negative" => "#,##0.00;(#,##0.00)",
            "duplicate-caption-unfiltered" or "duplicate-caption-equals" => "0.0",
            _ => "#,##0"
        };
        [Fact]
        public void Test_PivotNumericLabelRange_RejectsUnqualifiedOneDecimalCaptionBeforeWriting()
        {
            using var document = ExcelDocument.Create();
            var source = document.AddSheet("Source");
            source.Cell(1, 1).SetValue("Item");
            source.Cell(1, 2).SetValue("Sales");
            source.Cell(2, 1).SetValue(1.2d);
            source.Cell(2, 2).SetValue(10d);
            source.Cell(3, 1).SetValue(2.3d);
            source.Cell(3, 2).SetValue(20d);
            {
                var pivotOptions1 = new ExcelPivotTableOptions();
                pivotOptions1.RowFields.Add("Item");
                pivotOptions1.DataFields.Add(new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, displayName: "Metric"));
                pivotOptions1.Layout = ExcelPivotLayout.Tabular;
                pivotOptions1.PivotFilters.Add(ExcelPivotFilter.LabelGreaterThan("Item", "1.2"));
                pivotOptions1.FieldOptions.Add(new ExcelPivotFieldOptions("Item", numberFormat: "0.0"));
                pivotOptions1.Name = "FilteredPivot";
                source.AddPivotTable("A1:B3", "D4", pivotOptions1);
            }

            (string beforeView, string beforePivot) = PivotViewAndDefinitionXml(document, "Source");
            Assert.Throws<NotSupportedException>(() => source.MaterializePivotTable("FilteredPivot"));
            (string afterView, string afterPivot) = PivotViewAndDefinitionXml(document, "Source");
            Assert.Equal(beforeView, afterView);
            Assert.Equal(beforePivot, afterPivot);
        }

        [Theory]
        [InlineData("duplicate-caption-unfiltered", 60d, 8)]
        [InlineData("duplicate-caption-equals", 30d, 7)]
        public void Test_PivotDuplicateFormattedCaptions_TemplateFreePublicApi(string kind, double grand, int lastRow)
        {
            string file = $"pivot-label-number-{kind}-conformance.xlsx";
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus", file);
            string output = Path.Combine(_directoryWithFiles, $"Filter.label-number-{kind}.Authored.xlsx");
            using var oracle = ExcelDocumentReader.Open(path);
            var expected = oracle.GetSheet("Grouped").ReadRange($"A4:B{lastRow}");
            using (var document = ExcelDocument.Create())
            {
                var source = document.AddSheet("Source");
                source.Cell(1, 1).SetValue("Item");
                source.Cell(1, 2).SetValue("Sales");
                double[] keys =
                {
                    1.21d,
                    1.24d,
                    2.26d
                };
                for (int index = 0; index < keys.Length; index++)
                {
                    source.Cell(index + 2, 1).SetValue(keys[index]);
                    source.Cell(index + 2, 2).SetValue(10d * (index + 1));
                }

                var builder = new ExcelPivotTableOptions();
                builder.RowFields.Add("Item");
                builder.DataFields.Add(new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, displayName: "Metric"));
                builder.Layout = ExcelPivotLayout.Tabular;
                builder.FieldOptions.Add(new ExcelPivotFieldOptions("Item", numberFormat: "0.0"));
                if (kind == "duplicate-caption-equals")
                {
                    builder.PivotFilters.Add(ExcelPivotFilter.LabelEquals("Item", "1.2"));
                }

                {
                    builder.Name = "DuplicateCaptionPivot";
                    source.AddPivotTable("A1:B4", "D4", builder);
                }

                var result = source.MaterializePivotTable("DuplicateCaptionPivot");
                Assert.Equal($"D4:E{lastRow}", result.OutputRange);
                Assert.True(result.Mutation.PackageIsValid, string.Join(Environment.NewLine, result.Mutation.Diagnostics.Select(d => d.Message)));
                Assert.Equal(grand, source.GetPivotData("DuplicateCaptionPivot", "Metric").Value);
                Assert.Equal(10d, source.GetPivotData("DuplicateCaptionPivot", "Metric", new Dictionary<string, object?> { ["Item"] = 1.21d }).Value);
                Assert.Equal(20d, source.GetPivotData("DuplicateCaptionPivot", "Metric", new Dictionary<string, object?> { ["Item"] = 1.24d }).Value);
                document.Save(output);
            }

            using var reopened = ExcelDocumentReader.Open(output);
            var actual = reopened.GetSheet("Source").ReadRange($"D4:E{lastRow}");
            for (int row = 0; row <= lastRow - 4; row++)
                for (int column = 0; column < 2; column++)
                    AssertPivotLookupOracleValue(expected[row, column], actual[row, column]);
        }

        [Fact]
        public void Test_PivotFormattedNumericLabel_MidpointsUseExcelDisplayRounding() {
            Assert.Equal("3", ExcelNumberFormatDisplay.FormatNumericText(2.5d, 3U, null, "2.5"));
            Assert.Equal("-3", ExcelNumberFormatDisplay.FormatNumericText(-2.5d, 3U, null, "-2.5"));
        }

        [Theory]
        [InlineData("pivot-label-number-subtotal-conformance.xlsx")]
        [InlineData("pivot-label-number-subtotal-repeat-conformance.xlsx")]
        public void Test_PivotFormattedNumericSubtotal_ImportedViewAndLookupMatchExcel(string file) {
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus", file);
            string output = Path.Combine(_directoryWithFiles, "Materialized." + file);
            using var oracle = ExcelDocumentReader.Open(path);
            var expectedView = oracle.GetSheet("Grouped").ReadRange("A4:C10");
            var expectedLookups = oracle.GetSheet("Lookups").ReadRange("B1:B4");
            using (var document = ExcelDocument.Load(path)) {
                var grouped = document.GetSheet("Grouped");
                var result = grouped.MaterializePivotTable("LabelPivot");
                Assert.Equal("A4:C10", result.OutputRange);
                Assert.True(result.Mutation.PackageIsValid);
                Assert.Equal("#,##0", grouped.Cell(5, 1).GetStyle().NumberFormatCode);
                var lookups = document.GetSheet("Lookups");
                lookups.ClearCachedFormulaResults();
                Assert.Equal(4, lookups.RecalculateSupportedFormulas());
                document.Save(output);
            }
            using var reopened = ExcelDocumentReader.Open(output);
            var actualView = reopened.GetSheet("Grouped").ReadRange("A4:C10");
            for (int row = 0; row < 7; row++)
                for (int column = 0; column < 3; column++)
                    AssertPivotLookupOracleValue(expectedView[row, column], actualView[row, column]);
            var actualLookups = reopened.GetSheet("Lookups").ReadRange("B1:B4");
            for (int row = 0; row < 4; row++)
                AssertPivotLookupOracleValue(expectedLookups[row, 0], actualLookups[row, 0]);
        }

        [Fact]
        public void Test_PivotFormattedNumericSubtotal_TemplateFreePublicApi()
        {
            string output = Path.Combine(_directoryWithFiles, "Filter.label-number-subtotal.Authored.xlsx");
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus", "pivot-label-number-subtotal-conformance.xlsx");
            using var oracle = ExcelDocumentReader.Open(path);
            var expected = oracle.GetSheet("Grouped").ReadRange("A4:C10");
            using (var document = ExcelDocument.Create())
            {
                var source = document.AddSheet("Source");
                source.Cell(1, 1).SetValue("Quantity");
                source.Cell(1, 2).SetValue("Product");
                source.Cell(1, 3).SetValue("Sales");
                source.Cell(2, 1).SetValue(1000d);
                source.Cell(2, 2).SetValue("A");
                source.Cell(2, 3).SetValue(10d);
                source.Cell(3, 1).SetValue(1000d);
                source.Cell(3, 2).SetValue("B");
                source.Cell(3, 3).SetValue(20d);
                source.Cell(4, 1).SetValue(2000d);
                source.Cell(4, 2).SetValue("A");
                source.Cell(4, 3).SetValue(30d);
                {
                    var pivotOptions2 = new ExcelPivotTableOptions();
                    pivotOptions2.RowFields.Add("Quantity");
                    pivotOptions2.RowFields.Add("Product");
                    pivotOptions2.DataFields.Add(new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, displayName: "Metric"));
                    pivotOptions2.Layout = ExcelPivotLayout.Tabular;
                    pivotOptions2.FieldOptions.Add(new ExcelPivotFieldOptions("Quantity", numberFormat: "#,##0"));
                    pivotOptions2.Name = "FilteredPivot";
                    source.AddPivotTable("A1:C4", "E4", pivotOptions2);
                }

                var result = source.MaterializePivotTable("FilteredPivot");
                Assert.Equal("E4:G10", result.OutputRange);
                Assert.True(result.Mutation.PackageIsValid);
                Assert.Equal(60d, source.GetPivotData("FilteredPivot", "Metric").Value);
                var pivot = source.SdkWorksheetPart().PivotTableParts.Single().PivotTableDefinition!;
                Assert.All(pivot.PivotFields!.Elements<PivotField>().Take(2), field => Assert.False(field.ShowAll!.Value));
                document.Save(output);
            }

            using var reopened = ExcelDocumentReader.Open(output);
            var actual = reopened.GetSheet("Source").ReadRange("E4:G10");
            for (int row = 0; row < 7; row++)
                for (int column = 0; column < 3; column++)
                    AssertPivotLookupOracleValue(expected[row, column], actual[row, column]);
        }

        [Fact]
        public void Test_PivotExplicitShowAll_RejectsHeadlessMaterializationWithoutChangingView()
        {
            using var document = ExcelDocument.Create();
            var source = document.AddSheet("Source");
            source.Cell(1, 1).SetValue("Quantity");
            source.Cell(1, 2).SetValue("Product");
            source.Cell(1, 3).SetValue("Sales");
            source.Cell(2, 1).SetValue(1000d);
            source.Cell(2, 2).SetValue("A");
            source.Cell(2, 3).SetValue(10d);
            source.Cell(3, 1).SetValue(1000d);
            source.Cell(3, 2).SetValue("B");
            source.Cell(3, 3).SetValue(20d);
            source.Cell(4, 1).SetValue(2000d);
            source.Cell(4, 2).SetValue("A");
            source.Cell(4, 3).SetValue(30d);
            {
                var pivotOptions3 = new ExcelPivotTableOptions();
                pivotOptions3.RowFields.Add("Quantity");
                pivotOptions3.RowFields.Add("Product");
                pivotOptions3.DataFields.Add(new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, displayName: "Metric"));
                pivotOptions3.Layout = ExcelPivotLayout.Tabular;
                pivotOptions3.FieldOptions.Add(new ExcelPivotFieldOptions("Quantity", showAll: true));
                pivotOptions3.Name = "ShowAllPivot";
                source.AddPivotTable("A1:C4", "E4", pivotOptions3);
            }

            (string beforeView, string beforePivot) = PivotViewAndDefinitionXml(document, "Source");
            Assert.Throws<NotSupportedException>(() => source.MaterializePivotTable("ShowAllPivot"));
            (string afterView, string afterPivot) = PivotViewAndDefinitionXml(document, "Source");
            Assert.Equal(beforePivot, afterPivot);
            Assert.Equal(beforeView, afterView);
        }

        private static (string View, string Pivot) PivotViewAndDefinitionXml(ExcelDocument document, string sheetName)
        {
            using var snapshot = SdkPackageSnapshot.Open(document);
            var worksheetPart = snapshot.Worksheet(sheetName);
            return (worksheetPart.Worksheet.OuterXml, worksheetPart.PivotTableParts.Single().PivotTableDefinition!.OuterXml);
        }
    }
}