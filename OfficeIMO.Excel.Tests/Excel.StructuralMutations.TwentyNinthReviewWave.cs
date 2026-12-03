using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_ReferenceAlgebra_NormalizesEquivalentQuotedThreeDimensionalQualifiers() {
            ExcelReference combined = ExcelReference.Parse("'First Sheet:Last Sheet'!A1:B2");
            ExcelReference separate = ExcelReference.Parse("'First Sheet':'Last Sheet'!B2:C3");

            Assert.True(combined.Intersects(separate));
            Assert.Equal("'First Sheet:Last Sheet'!B2", combined.Intersect(separate)!.ToString());
            Assert.Equal("'First Sheet:Last Sheet'!A1:C3", combined.BoundingUnion(separate).ToString());
            Assert.Equal(
                ExcelReference.Parse("'First Sheet':'Last Sheet'!A1:B2"),
                combined);
            Assert.Equal(
                ExcelReference.Parse("'First Sheet':'Last Sheet'!A1:B2").GetHashCode(),
                combined.GetHashCode());

            Assert.Equal(
                ExcelReference.Parse("'First''s:Last''s'!A1"),
                ExcelReference.Parse("'First''s':'Last''s'!A1"));
            Assert.Equal(
                ExcelReference.Parse("'[Book.xlsx]First Sheet:[Book.xlsx]Last Sheet'!A1"),
                ExcelReference.Parse("'[Book.xlsx]First Sheet':'[Book.xlsx]Last Sheet'!A1"));
        }

        [Fact]
        public void Test_RemoveWorksheet_PreflightsRelationshipBeforePivotInteractionCleanup()
        {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sales = document.AddSheet("Sales");
            sales.Cell(1, 1).SetValue("Region");
            sales.Cell(1, 2).SetValue("Sales");
            sales.Cell(2, 1).SetValue("East");
            sales.Cell(2, 2).SetValue(10d);
            sales.AddPivotTable("A1:B2", "D2", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            document.AddPivotSlicer("SalesPivot", "Region", "Sales", new ExcelSlicerViewOptions { Name = "RegionFilter" });
            Assert.Single(document.GetPivotInteractions());
            const int relationships = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships;
            string relationshipId = sales.SheetEntryMarkup.Attribute(relationships, "id")!;
            sales.SheetEntryMarkup.SetAttribute(relationships, "id", "missingRelationship");
            try
            {
                Assert.Throws<InvalidDataException>(() => document.RemoveWorksheet("Sales"));
                Assert.Single(document.GetPivotInteractions());
                Assert.Contains(document.Sheets, sheet => sheet.Name == "Sales");
            }
            finally
            {
                sales.SheetEntryMarkup.SetAttribute(relationships, "id", relationshipId);
            }

            document.RemoveWorksheet("Sales");
            Assert.Empty(document.GetPivotInteractions());
            Assert.DoesNotContain(document.Sheets, sheet => sheet.Name == "Sales");
        }
    }
}