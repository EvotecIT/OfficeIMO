using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_CellShifts_ClearSpansOnlyOnChangedRows() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("A");
            sheet.Cell(1, 2).SetValue("B");
            sheet.Cell(1, 3).SetValue("C");
            sheet.Cell(2, 1).SetValue("Keep");
            ExcelWorksheetGrid grid = sheet.GetWorksheetGridIncludingPendingCells();
            ExcelGridRow changed = grid.Rows.Single(row => row.RowIndex == 1U);
            ExcelGridRow unchanged = grid.Rows.Single(row => row.RowIndex == 2U);
            changed.Spans = "1:3";
            unchanged.Spans = "1:1";

            sheet.InsertCells("B1:C1", ExcelCellShiftDirection.Right);

            Assert.Null(changed.Spans);
            Assert.Equal("1:1", unchanged.Spans);
            Assert.Equal("B", sheet.Cell(1, 4).GetValue<string>());
            Assert.Equal("C", sheet.Cell(1, 5).GetValue<string>());

            changed.Spans = "1:5";
            sheet.DeleteCells("B1:C1", ExcelCellShiftDirection.Left);

            Assert.Null(changed.Spans);
            Assert.Equal("B", sheet.Cell(1, 2).GetValue<string>());
            Assert.Equal("C", sheet.Cell(1, 3).GetValue<string>());
            Assert.Equal("1:1", unchanged.Spans);
        }

        [Fact]
        public void Test_StructuralReferenceRewrites_InvalidatePivotCacheRecordsAcrossMutationKinds()
        {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Region");
            sheet.Cell(1, 2).SetValue("Sales");
            sheet.Cell(2, 1).SetValue("East");
            sheet.Cell(2, 2).SetValue(10d);
            sheet.Cell(3, 1).SetValue("West");
            sheet.Cell(3, 2).SetValue(20d);
            sheet.AddPivotTable("A1:B3", "F5", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            using ExcelDocument inserted = SdkPackageSnapshot.EditAndLoad(document, SeedPivotCacheRecords);
            inserted.GetSheet("Data").InsertColumnsTransactional(1);
            AssertPivotCacheInvalidated(inserted, "B1:C3");
            using ExcelDocument shifted = SdkPackageSnapshot.EditAndLoad(inserted, SeedPivotCacheRecords);
            shifted.GetSheet("Data").InsertCells("A1:A3", ExcelCellShiftDirection.Right);
            AssertPivotCacheInvalidated(shifted, "C1:D3");
            using ExcelDocument moved = SdkPackageSnapshot.EditAndLoad(shifted, SeedPivotCacheRecords);
            moved.GetSheet("Data").Range("C1:D3").MoveTo("A1");
            AssertPivotCacheInvalidated(moved, "A1:B3");
        }

        [Fact]
        public void Test_RangeMovePlan_RejectsLegacyCommentVmlAnchorOverflow() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Keep");
            sheet.SetComment("A1", "Anchored note");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.PlanMoveRange("A1", "XFD1"));

            Assert.Contains("VML anchor", exception.Message);
            Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());
            Assert.Equal("Anchored note", sheet.GetComments().Single().Text);
        }

        [Fact]
        public void Test_InCellImageRemoval_ReclaimsExclusiveRichValueChain() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            byte[] image = { 1, 2, 3, 4 };

            for (int cycle = 0; cycle < 2; cycle++) {
                sheet.SetInCellImage(1, 1, image);
                Assert.True(sheet.RemoveInCellImage(1, 1));

                using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
                WorkbookPart workbookPart = snapshot.WorkbookPart;
                Assert.Empty(workbookPart.RdRichValueParts);
                Assert.Null(workbookPart.CellMetadataPart!.Metadata!.GetFirstChild<ValueMetadata>());
                Assert.DoesNotContain(workbookPart.Parts.Select(pair => pair.OpenXmlPart).OfType<ExtendedPart>(),
                    part => part.RelationshipType.Contains("richValueRel", StringComparison.Ordinal));
            }
            Assert.Empty(sheet.GetInCellImages());
            Assert.Empty(document.ValidateOpenXml());
        }

        private static void SeedPivotCacheRecords(SpreadsheetDocument package) {
            PivotTableCacheDefinitionPart cachePart = package.WorkbookPart!.WorksheetParts.Single()
                .PivotTableParts.Single().PivotTableCacheDefinitionPart!;
            PivotCacheDefinition definition = cachePart.PivotCacheDefinition!;
            definition.RefreshOnLoad = false;
            definition.SaveData = true;
            definition.RecordCount = 1U;
            PivotTableCacheRecordsPart recordsPart = cachePart.PivotTableCacheRecordsPart
                ?? cachePart.AddNewPart<PivotTableCacheRecordsPart>();
            recordsPart.PivotCacheRecords = new PivotCacheRecords(new PivotCacheRecord()) { Count = 1U };
        }

        private static void AssertPivotCacheInvalidated(ExcelDocument document, string expectedSourceReference) {
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            PivotTableCacheDefinitionPart cachePart = snapshot.Worksheet("Data")
                .PivotTableParts.Single().PivotTableCacheDefinitionPart!;
            Assert.Equal(expectedSourceReference, cachePart.PivotCacheDefinition!.CacheSource!.WorksheetSource!.Reference!.Value);
            Assert.True(cachePart.PivotCacheDefinition!.RefreshOnLoad!.Value);
            Assert.False(cachePart.PivotCacheDefinition.SaveData!.Value);
            Assert.Equal(0U, cachePart.PivotCacheDefinition.RecordCount!.Value);
            Assert.Equal(0U, cachePart.PivotTableCacheRecordsPart!.PivotCacheRecords!.Count!.Value);
            Assert.Empty(cachePart.PivotTableCacheRecordsPart.PivotCacheRecords.Elements<PivotCacheRecord>());
        }
    }
}
