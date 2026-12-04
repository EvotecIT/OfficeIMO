using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_PreservesExternalPivotWorksheetSources() {
            using var created = ExcelDocument.Create(new MemoryStream());
            CreatePivotSheet(created);
            using var document = EditSheetPartAndLoad(created, "Data", part => {
                PivotCacheDefinition definition = Assert.Single(part.PivotTableParts)
                    .PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
                WorksheetSource source = definition.CacheSource!.WorksheetSource!;
                source.Id = "rIdExternal";
                source.Sheet = "Data";
                source.Reference = $"A{ExcelA1.MaxRows}";
                definition.RefreshOnLoad = false;
                definition.SaveData = true;
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(1);

            PivotCacheDefinition saved = Assert.Single(sheet.SdkWorksheetPart().PivotTableParts)
                .PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
            Assert.Equal($"A{ExcelA1.MaxRows}", saved.CacheSource!.WorksheetSource!.Reference!.Value);
            Assert.False(saved.RefreshOnLoad!.Value);
            Assert.True(saved.SaveData!.Value);
        }

        [Fact]
        public void Test_StructuralRows_PreservesSameRowTableFormulaAtFirstDataRow() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authored = created.AddSheet("Data");
            authored.Cell(1, 1).SetValue("Value");
            authored.Cell(1, 2).SetValue("Result");
            authored.Cell(2, 1).SetValue(10);
            authored.Cell(3, 1).SetValue(20);
            authored.AddTable(
                "A1:B3",
                hasHeader: true,
                name: "CalculatedData",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using var document = EditSheetPartAndLoad(created, "Data", part =>
                Assert.Single(part.TableDefinitionParts).Table!.Descendants<TableColumn>()
                    .Single(column => column.Name?.Value == "Result")
                    .Append(new CalculatedColumnFormula("A2*2")));
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(2);

            Table table = Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts).Table!;
            Assert.Equal("A1:B4", table.Reference!.Value);
            Assert.Equal("A2*2", Assert.Single(table.Descendants<CalculatedColumnFormula>()).Text);
        }

        [Fact]
        public void Test_StructuralRows_RequestsRecalculationForDataTableOnlyWorkbook() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authored = created.AddSheet("Data");
            authored.Cell(1, 1).SetValue(1);
            authored.Cell(2, 2).SetValue(2);
            ExcelGridCell owner = ExcelWorksheetScan.Cells(authored.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B2");
            owner.CellFormula = new ExcelGridFormula {
                FormulaType = ExcelFormulaKind.DataTable,
                Reference = "B2:B3",
                R1 = "A1"
            };
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Workbook workbook = package.WorkbookPart!.Workbook;
                workbook.RemoveAllChildren<CalculationProperties>();
                workbook.Append(new CalculationProperties {
                    CalculationMode = CalculateModeValues.Manual,
                    FullCalculationOnLoad = false,
                    ForceFullCalculation = false
                });
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(1);

            CalculationProperties calculation =
                document.SdkWorkbookPart().Workbook.GetFirstChild<CalculationProperties>()!;
            Assert.True(calculation.FullCalculationOnLoad!.Value);
            Assert.True(calculation.ForceFullCalculation!.Value);
        }
    }
}
