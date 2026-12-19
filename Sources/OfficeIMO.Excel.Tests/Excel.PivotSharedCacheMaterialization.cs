using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private static string PivotSharedCacheOraclePath => Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
            "Documents", "ExcelPivotCorpus", "pivot-shared-cache-views-conformance.xlsx");

        [Fact]
        public void Test_PivotSharedCacheMaterialization_RefreshesBothExcelAuthoredViews() {
            string path = Path.Combine(_directoryWithFiles, "PivotSharedCache.Materialized.xlsx");
            File.Copy(PivotSharedCacheOraclePath, path, true);
            using (var document = ExcelDocument.Load(path)) {
                ExcelSheet rows = document.GetSheet("Rows");
                ExcelSheet columns = document.GetSheet("Columns");
                using (var snapshot = SdkPackageSnapshot.Open(document)) {
                    PivotTableCacheDefinitionPart sharedCache = snapshot.Worksheet("Rows").PivotTableParts.Single().PivotTableCacheDefinitionPart!;
                    Assert.Same(sharedCache, snapshot.Worksheet("Columns").PivotTableParts.Single().PivotTableCacheDefinitionPart);
                }
                Assert.Equal(100d, rows.GetPivotData("RowsPivot", "Metric").Value);
                Assert.Equal(100d, columns.GetPivotData("ColumnsPivot", "Metric").Value);
                document.GetSheet("Source").Cell(2, 2).Value(50d);

                var result = rows.MaterializePivotTable("RowsPivot");

                Assert.True(result.Mutation.PackageIsValid, string.Join(Environment.NewLine,
                    result.Mutation.Diagnostics.Select(diagnostic => diagnostic.Message)));
                Assert.Equal(new[] { "RowsPivot", "ColumnsPivot" }, result.AffectedPivotTables);
                Assert.Equal(140d, rows.GetPivotData("RowsPivot", "Metric").Value);
                Assert.Equal(140d, columns.GetPivotData("ColumnsPivot", "Metric").Value);
                using (var snapshot = SdkPackageSnapshot.Open(document)) {
                    PivotTableCacheDefinitionPart cache = snapshot.Worksheet("Rows").PivotTableParts.Single().PivotTableCacheDefinitionPart!;
                    Assert.Same(cache, snapshot.Worksheet("Columns").PivotTableParts.Single().PivotTableCacheDefinitionPart);
                    Assert.Equal(4U, cache.PivotCacheDefinition!.RecordCount!.Value);
                    Assert.Equal(4U, cache.PivotTableCacheRecordsPart!.PivotCacheRecords!.Count!.Value);
                }
                document.Save();
            }
            using var reopened = ExcelDocument.Load(path);
            Assert.Equal(140d, reopened.GetSheet("Rows").GetPivotData("RowsPivot", "Metric").Value);
            Assert.Equal(140d, reopened.GetSheet("Columns").GetPivotData("ColumnsPivot", "Metric").Value);
            Assert.Empty(reopened.ValidateDocument());
        }

        [Fact]
        public void Test_PivotSharedCacheMaterialization_CombinedBudgetPreservesBothViews() {
            using var document = ExcelDocument.Load(PivotSharedCacheOraclePath);
            ExcelSheet rows = document.GetSheet("Rows");
            ExcelSheet columns = document.GetSheet("Columns");
            byte[] rowBefore = CapturePivotWorksheet(rows);
            byte[] columnBefore = CapturePivotWorksheet(columns);
            XElement cacheBefore = PivotCacheContent(rows);
            document.GetSheet("Source").Cell(2, 2).Value(50d);

            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => rows.MaterializePivotTable("RowsPivot",
                new ExcelMutationPlanOptions { MaxAffectedCells = 20 }));

            Assert.Equal(rowBefore, CapturePivotWorksheet(rows));
            Assert.Equal(columnBefore, CapturePivotWorksheet(columns));
            Assert.True(XNode.DeepEquals(cacheBefore, PivotCacheContent(rows)));
        }

        [Fact]
        public void Test_PivotSharedCacheMaterialization_UnsupportedSiblingPreservesCacheAndViews() {
            using var document = LoadEditedPivotFixture(PivotSharedCacheOraclePath, package =>
                SdkPivotDefinition(package, "Columns").DataFields!
                    .Elements<DataField>().Single().ShowDataAs = ShowDataAsValues.PercentOfTotal);
            ExcelSheet rows = document.GetSheet("Rows");
            ExcelSheet columns = document.GetSheet("Columns");
            byte[] rowBefore = CapturePivotWorksheet(rows);
            byte[] columnBefore = CapturePivotWorksheet(columns);
            XElement cacheBefore = PivotCacheContent(rows);
            document.GetSheet("Source").Cell(2, 2).Value(50d);

            Assert.Throws<NotSupportedException>(() => rows.MaterializePivotTable("RowsPivot"));

            Assert.Equal(rowBefore, CapturePivotWorksheet(rows));
            Assert.Equal(columnBefore, CapturePivotWorksheet(columns));
            Assert.True(XNode.DeepEquals(cacheBefore, PivotCacheContent(rows)));
        }

        /// <summary>
        /// The saved cache definition of the single pivot table on <paramref name="sheet"/>, without its namespace
        /// declarations. A cache definition the engine has read is written back by its pivot writer, which may spell the
        /// namespaces with other prefixes than the source part; names, attributes and values must stay the same.
        /// </summary>
        private static XElement PivotCacheContent(ExcelSheet sheet) {
            XElement cache = XElement.Parse(ReadPivotWorksheetAndCacheXml(sheet).Cache);
            foreach (XAttribute declaration in cache.DescendantsAndSelf().Attributes().Where(attribute => attribute.IsNamespaceDeclaration).ToArray()) {
                declaration.Remove();
            }
            return cache;
        }
    }
}
