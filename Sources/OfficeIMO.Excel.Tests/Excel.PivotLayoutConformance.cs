using OfficeIMO.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_PivotLayoutMaterialization_RejectsAmbiguousMeasureCaptionsBeforeMutation() {
            using var document = LoadEditedPivotFixture(PivotLayoutOraclePath, package =>
                SdkPivotDefinition(package, "ScalarCol").DataFields!.Elements<DataField>().Last().Name = "revenue");
            var sheet = document.GetSheet("ScalarCol");
            string before = sheet.SdkWorksheetPart().Worksheet.OuterXml;
            Assert.Throws<InvalidOperationException>(() => sheet.MaterializePivotTable("PivotScalarCol"));
            Assert.Equal(before, sheet.SdkWorksheetPart().Worksheet.OuterXml);
        }

        [Fact]
        public void Test_AddPivotTable_RejectsAmbiguousMeasureCaptionsBeforeCreatingParts()
        {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Source");
            sheet.Cell(1, 1).SetValue("Key");
            sheet.Cell(1, 2).SetValue("Amount");
            sheet.Cell(2, 1).SetValue("A");
            sheet.Cell(2, 2).SetValue(1d);
            Assert.Throws<ArgumentException>(() => sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions { Name = "Pivot", RowFields = new[] { "Key" }, DataFields = new[] { new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Sum, "Revenue"), new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Count, "revenue") } }));
            Assert.Empty(sheet.SdkWorksheetPart().PivotTableParts);
        }

        [Theory]
        [InlineData(false, false, 2)]
        [InlineData(true, false, 2)]
        [InlineData(false, true, 0)]
        public void Test_AddPivotTable_RejectsInvalidValuesPositionBeforeCreatingParts(bool valuesOnRows, bool singleMeasure, int position)
        {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Source");
            sheet.Cell(1, 1).SetValue("Region");
            sheet.Cell(1, 2).SetValue("Channel");
            sheet.Cell(1, 3).SetValue("Sales");
            sheet.Cell(2, 1).SetValue("East");
            sheet.Cell(2, 2).SetValue("Retail");
            sheet.Cell(2, 3).SetValue(10d);
            var measures = new List<ExcelPivotDataField>
            {
                new("Sales", ExcelPivotDataFunction.Sum, "Metric")
            };
            if (!singleMeasure)
                measures.Add(new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Count, "Count"));
            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.AddPivotTable("A1:C2", "E1", options: new ExcelPivotTableOptions { ValuesAxisPosition = position, Name = "Pivot", RowFields = new[] { "Region" }, ColumnFields = new[] { "Channel" }, DataFields = (measures)is { } authoredDataFields1 ? System.Linq.Enumerable.ToList(authoredDataFields1) : System.Array.Empty<ExcelPivotDataField>(), DataOnRows = valuesOnRows }));
            Assert.Empty(sheet.SdkWorksheetPart().PivotTableParts);
            Assert.Null(document.SdkWorkbookPart().Workbook.PivotCaches);
            Assert.Empty(sheet.GetPivotTables());
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_PivotLayoutLookup_RejectsRepeatedPrefixWithoutPreviousItem() {
            using var document = LoadEditedPivotFixture(PivotLayoutOraclePath, package =>
                SdkPivotDefinition(package, "BothRow").RowItems!.Elements<RowItem>().First().RepeatedItemCount = 1);
            var sheet = document.GetSheet("BothRow");
            Assert.Throws<NotSupportedException>(() => sheet.GetPivotData("PivotBothRow", "Revenue"));
        }

        [Theory]
        [InlineData(false, "F1:O7")]
        [InlineData(true, "F1:J14")]
        public void Test_PivotLayoutMaterialization_CreatesMultipleMeasuresWithoutTemplate(bool valuesOnRows, string range)
        {
            string output = Path.Combine(_directoryWithFiles, valuesOnRows ? "MultiTemplateRows.xlsx" : "MultiTemplateColumns.xlsx");
            using var oracle = ExcelDocumentReader.Open(PivotLayoutOraclePath);
            var source = oracle.GetSheet("Source").ReadRange("A1:D9");
            using (var document = ExcelDocument.Create(output))
            {
                var sheet = document.AddSheet("Sales");
                for (int row = 1; row <= 9; row++)
                    for (int column = 1; column <= 4; column++)
                        if (source[row - 1, column - 1] != null)
                            sheet.Cell(row, column).SetValue(source[row - 1, column - 1]);
                sheet.AddPivotTable("A1:D9", "F1", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, ColumnFields = new[] { "Product" }, DataFields = new[] { new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Sum, "Revenue"), new ExcelPivotDataField("Units", ExcelPivotDataFunction.Average, "AvgUnits"), new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Count, "Entries") }, Layout = ExcelPivotLayout.Tabular, DataOnRows = valuesOnRows });
                Assert.True(Assert.Single(sheet.GetPivotTables()).HasValuesAxisField);
                var result = sheet.MaterializePivotTable("SalesPivot");
                Assert.Equal(range, result.OutputRange);
                Assert.True(result.Mutation.PackageIsValid);
                Assert.Equal(48d, sheet.GetPivotData("SalesPivot", "Revenue").Value);
                Assert.Equal(2.375d, sheet.GetPivotData("SalesPivot", "AvgUnits").Value);
                Assert.Equal(7d, sheet.GetPivotData("SalesPivot", "Entries").Value);
                document.Save();
            }

            using var reopened = ExcelDocument.Load(output);
            Assert.Equal(2.375d, reopened.GetSheet("Sales").GetPivotData("SalesPivot", "AvgUnits").Value);
        }

        [Fact]
        public void Test_PivotLayoutMaterialization_BudgetsMeasureVisitsBeforeMutation() {
            using var document = LoadEditedPivotFixture(PivotLayoutOraclePath, package => {
                var definition = SdkPivotDefinition(package, "ScalarCol");
                var original = definition.DataFields!.Elements<DataField>().First();
                definition.DataFields.RemoveAllChildren();
                for (int index = 0; index < 256; index++) {
                    var measure = (DataField)original.CloneNode(true);
                    measure.Name = "Measure" + index;
                    definition.DataFields.AppendChild(measure);
                }
                definition.DataFields.Count = 256;
            });
            var sheet = document.GetSheet("ScalarCol");
            string before = sheet.SdkWorksheetPart().Worksheet.OuterXml;
            var exception = Assert.Throws<InvalidOperationException>(() => sheet.MaterializePivotTable("PivotScalarCol", new ExcelMutationPlanOptions { MaximumAffectedCells = 512 }));
            Assert.Contains("measure input visits", exception.Message);
            Assert.Equal(before, sheet.SdkWorksheetPart().Worksheet.OuterXml);
        }

        /// <summary>Loads a workbook after the SDK edited its pivot fixture markup in a copy of the file.</summary>
        private static ExcelDocument LoadEditedPivotFixture(string path, Action<DocumentFormat.OpenXml.Packaging.SpreadsheetDocument> edit) =>
            ExcelDocument.Load(new MemoryStream(SdkPackageSnapshot.Edit(File.ReadAllBytes(path), edit)));

        /// <summary>The single pivot table definition on <paramref name="sheetName"/> in an SDK package.</summary>
        private static PivotTableDefinition SdkPivotDefinition(DocumentFormat.OpenXml.Packaging.SpreadsheetDocument package, string sheetName) {
            var workbook = package.WorkbookPart!;
            Sheet entry = workbook.Workbook.Sheets!.Elements<Sheet>().First(candidate => candidate.Name?.Value == sheetName);
            var worksheet = (DocumentFormat.OpenXml.Packaging.WorksheetPart)workbook.GetPartById(entry.Id!.Value!);
            return worksheet.PivotTableParts.Single().PivotTableDefinition!;
        }

        /// <summary>The cache definition of the single pivot table on <paramref name="sheetName"/> in an SDK package.</summary>
        private static PivotCacheDefinition SdkPivotCacheDefinition(DocumentFormat.OpenXml.Packaging.SpreadsheetDocument package, string sheetName) =>
            ((DocumentFormat.OpenXml.Packaging.PivotTablePart)SdkPivotDefinition(package, sheetName).OpenXmlPart!)
                .PivotTableCacheDefinitionPart!.PivotCacheDefinition!;

        private static string PivotLayoutOraclePath => Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus", "layout-conformance.xlsx");
        [Fact]
        public void Test_PivotLayoutLookup_MatchesNativeValuesAxesAndRepeatedPrefixes() {
            using var oracle = ExcelDocumentReader.Open(PivotLayoutOraclePath);
            var expected = oracle.GetSheet("Lookups").ReadRange("B1:B324");
            using var document = ExcelDocument.Load(PivotLayoutOraclePath);
            var lookup = document.GetSheet("Lookups");
            lookup.ClearCachedFormulaResults();
            Assert.Equal(324, lookup.RecalculateSupportedFormulas());
            for (int row = 1; row <= 324; row++) AssertPivotLookupOracleValue(expected[row - 1, 0], lookup.Cell(row, 2).GetValue().Value);
        }

        [Theory]
        [InlineData("BothCol", "A1:J7", 0)]
        [InlineData("BothRow", "A1:E14", 1)]
        [InlineData("RowCol", "A1:D5", 2)]
        [InlineData("RowRow", "A1:C13", 3)]
        [InlineData("ColCol", "A1:I4", 4)]
        [InlineData("ColRow", "A1:D5", 5)]
        [InlineData("ScalarCol", "A1:C2", 6)]
        [InlineData("ScalarRow", "A1:B4", 7)]
        [InlineData("BothColOuter", "A1:J7", 8)]
        [InlineData("BothRowOuter", "A1:E14", 9)]
        [InlineData("RowRowOuter", "A1:C13", 10)]
        [InlineData("ColColOuter", "A1:I4", 11)]
        public void Test_PivotLayoutMaterialization_MatchesNativeMeasuresAndReopens(string name, string range, int profile) {
            using var oracle = ExcelDocumentReader.Open(PivotLayoutOraclePath);
            var expected = oracle.GetSheet("Lookups").ReadRange($"B{profile * 27 + 1}:B{profile * 27 + 27}");
            string output = Path.Combine(_directoryWithFiles, name + ".MultiMeasure.xlsx");
            using (var document = ExcelDocument.Load(PivotLayoutOraclePath)) {
                var result = document.GetSheet(name).MaterializePivotTable("Pivot" + name);
                Assert.Equal(range, result.OutputRange);
                Assert.True(result.Mutation.PackageIsValid, string.Join(Environment.NewLine, result.Mutation.Diagnostics.Select(d => d.Message)));
                var lookup = document.GetSheet("Lookups");
                lookup.ClearCachedFormulaResults();
                Assert.Equal(324, lookup.RecalculateSupportedFormulas());
                for (int index = 0; index < 27; index++)
                    AssertPivotLookupOracleValue(expected[index, 0], lookup.Cell(profile * 27 + index + 1, 2).GetValue().Value);
                document.Save(output);
            }
            using var reopened = ExcelDocumentReader.Open(output);
            var actual = reopened.GetSheet("Lookups").ReadRange($"B{profile * 27 + 1}:B{profile * 27 + 27}");
            for (int index = 0; index < 27; index++) AssertPivotLookupOracleValue(expected[index, 0], actual[index, 0]);
        }
    }
}