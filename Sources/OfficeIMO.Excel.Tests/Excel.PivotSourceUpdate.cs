using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_UpdatePivotTableSource_InvalidatesStaleCacheAndRefreshesOnOpen()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelPivotTable.UpdateSource.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath))
            {
                ExcelSheet original = document.AddSheet("Original");
                WritePivotSource(original, "Region", "Product", "Sales", 3);
                original.AddPivotTable("A1:C4", "E2", options: new ExcelPivotTableOptions { SaveSourceData = true, Name = "SalesPivot", RowFields = new[] { "Region" }, ColumnFields = new[] { "Product" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Total Sales") } });
                ExcelSheet mismatch = document.AddSheet("Mismatch");
                WritePivotSource(mismatch, "Area", "Product", "Sales", 4);
                InvalidOperationException mismatchException = Assert.Throws<InvalidOperationException>(() => original.UpdatePivotTableSource("SalesPivot", mismatch, "A1:C5"));
                Assert.Contains("do not match", mismatchException.Message, StringComparison.OrdinalIgnoreCase);
                Assert.Equal("Original", Assert.Single(document.GetPivotTables()).SourceSheet);
                ExcelSheet expanded = document.AddSheet("Expanded");
                WritePivotSource(expanded, "Region", "Product", "Sales", 4);
                ExcelPivotSourceUpdateResult update = original.UpdatePivotTableSource("SalesPivot", expanded, "$A$1:$C$5");
                Assert.Equal("SalesPivot", update.PivotTableName);
                Assert.Equal("Expanded", update.SourceSheet);
                Assert.Equal("A1:C5", update.SourceRange);
                Assert.Equal(3U, update.InvalidatedCachedRecordCount);
                Assert.Equal(new[] { "SalesPivot" }, update.AffectedPivotTables);
                ExcelPivotTableInfo pivot = Assert.Single(document.GetPivotTables());
                Assert.Equal("Expanded", pivot.SourceSheet);
                Assert.Equal("A1:C5", pivot.SourceRange);
                Assert.True(pivot.RefreshOnOpen);
                Assert.False(pivot.SaveSourceData);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                PivotTablePart pivotPart = spreadsheet.WorkbookPart!.WorksheetParts.SelectMany(part => part.PivotTableParts).Single();
                PivotCacheDefinition cache = pivotPart.PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
                WorksheetSource source = cache.CacheSource!.WorksheetSource!;
                PivotCacheRecords records = pivotPart.PivotTableCacheDefinitionPart.PivotTableCacheRecordsPart!.PivotCacheRecords!;
                Assert.Equal("Expanded", source.Sheet!.Value);
                Assert.Equal("A1:C5", source.Reference!.Value);
                Assert.Null(source.Name);
                Assert.Null(source.Id);
                Assert.Equal(4U, cache.RecordCount!.Value);
                Assert.True(cache.RefreshOnLoad!.Value);
                Assert.False(cache.SaveData!.Value);
                Assert.Equal(0U, records.Count!.Value);
                Assert.Empty(records.ChildElements);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly }))
            {
                ExcelPivotTableInfo pivot = Assert.Single(document.GetPivotTables());
                Assert.Equal("Expanded", pivot.SourceSheet);
                Assert.Equal("A1:C5", pivot.SourceRange);
                Assert.Empty(document.ValidateOpenXml());
            }
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_UpdatePivotTableSource_ClearsNamedAndExternalSourceAttributes(bool useNamedSource)
        {
            string sourceKind = useNamedSource ? "Named" : "External";
            string filePath = Path.Combine(_directoryWithFiles, $"ExcelPivotTable.UpdateSource.{sourceKind}.xlsx");
            using (ExcelDocument created = ExcelDocument.Create())
            {
                ExcelSheet createdSheet = created.AddSheet("Original");
                WritePivotSource(createdSheet, "Region", "Product", "Sales", 3);
                createdSheet.AddPivotTable("A1:C4", "E2", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
                using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                    WorkbookPart workbookPart = package.WorkbookPart!;
                    Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == "Original");
                    PivotTableCacheDefinitionPart editedCachePart = ((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!)).PivotTableParts.Single().PivotTableCacheDefinitionPart!;
                    PivotCacheDefinition cache = editedCachePart.PivotCacheDefinition!;
                    WorksheetSource editedSource = cache.CacheSource!.WorksheetSource!;
                    editedSource.Sheet = null;
                    editedSource.Reference = null;
                    if (useNamedSource)
                    {
                        editedSource.Name = "ExistingNamedSource";
                    }
                    else
                    {
                        ExternalRelationship relationship = editedCachePart.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath", new Uri("https://example.test/source.xlsx"), "rIdExternalSource");
                        editedSource.Id = relationship.Id;
                    }
                });

                ExcelSheet original = document["Original"];
                ExcelSheet expanded = document.AddSheet("Expanded");
                WritePivotSource(expanded, "Region", "Product", "Sales", 4);
                original.UpdatePivotTableSource("SalesPivot", expanded, "A1:C5");
                using (var snapshot = SdkPackageSnapshot.Open(document))
                {
                    PivotTableCacheDefinitionPart cachePart = snapshot.Worksheet("Original").PivotTableParts.Single().PivotTableCacheDefinitionPart!;
                    WorksheetSource source = cachePart.PivotCacheDefinition!.CacheSource!.WorksheetSource!;
                    Assert.Equal("Expanded", source.Sheet!.Value);
                    Assert.Equal("A1:C5", source.Reference!.Value);
                    Assert.Null(source.Name);
                    Assert.Null(source.Id);
                    Assert.Empty(cachePart.ExternalRelationships);
                }
                document.Save(filePath);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateOpenXml());
            }
        }

        [Fact]
        public void Test_UpdatePivotTableSource_RequiresStableFieldCountWhenHeaderNamesAreRelaxed()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelPivotTable.UpdateSource.RelaxedHeaders.xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet original = document.AddSheet("Original");
            WritePivotSource(original, "Region", "Product", "Sales", 3);
            original.AddPivotTable("A1:C4", "E2", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            ExcelSheet renamed = document.AddSheet("Renamed");
            WritePivotSource(renamed, "Area", "Item", "Amount", 4);
            var relaxed = new ExcelPivotSourceUpdateOptions
            {
                RequireMatchingHeaders = false
            };
            ExcelPivotSourceUpdateResult update = original.UpdatePivotTableSource("SalesPivot", renamed, "A1:C5", relaxed);
            Assert.Equal("Renamed", update.SourceSheet);
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => original.UpdatePivotTableSource("SalesPivot", renamed, "A1:B5", relaxed));
            Assert.Contains("field count", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        private static void WritePivotSource(ExcelSheet sheet, string firstHeader, string secondHeader, string thirdHeader, int dataRows) {
            sheet.Cell(1, 1).SetValue(firstHeader);
            sheet.Cell(1, 2).SetValue(secondHeader);
            sheet.Cell(1, 3).SetValue(thirdHeader);
            for (int row = 0; row < dataRows; row++) {
                sheet.Cell(row + 2, 1).SetValue(row % 2 == 0 ? "East" : "West");
                sheet.Cell(row + 2, 2).SetValue(row % 2 == 0 ? "A" : "B");
                sheet.Cell(row + 2, 3).SetValue((row + 1) * 10);
            }
        }
    }
}