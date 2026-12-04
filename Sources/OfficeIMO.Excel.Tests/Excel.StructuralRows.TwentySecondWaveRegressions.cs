using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RejectsWorkbookOwnedPivotConsolidationDeletion() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authored = created.AddSheet("Data");
            authored.Cell(5, 1).SetValue(1);
            authored.Cell(6, 1).SetValue(2);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                PivotTableCacheDefinitionPart cachePart =
                    package.WorkbookPart!.AddNewPart<PivotTableCacheDefinitionPart>();
                cachePart.PivotCacheDefinition = new PivotCacheDefinition(
                    new CacheSource(
                        new Consolidation(
                            new RangeSets(new RangeSet {
                                Sheet = "Data",
                                Reference = "A5:A6"
                            }) { Count = 1U })) {
                        Type = SourceValues.Consolidation
                    });
            });
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(5, 2));

            Assert.Contains("complete consolidation source range", exception.Message);
            Assert.Equal("A5:A6", Assert.Single(Assert.Single(document.SdkWorkbookPart().PivotTableCacheDefinitionParts)
                .PivotCacheDefinition!.Descendants<RangeSet>()).Reference!.Value);
            Assert.Equal(1, sheet.Cell(5, 1).GetValue<int>());
            Assert.Equal(2, sheet.Cell(6, 1).GetValue<int>());
        }

        [Fact]
        public void Test_StructuralRows_PreservesBackslashPrefixedDefinedNames() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetFormula(@"\A5+1");

            sheet.InsertRows(5);
            Assert.Equal(@"\A5+1", sheet.GetFormulaText(1, 1));

            sheet.DeleteRows(5);
            Assert.Equal(@"\A5+1", sheet.GetFormulaText(1, 1));
        }
    }
}
