using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_TableResize_RemovesAndClampsSortConditionsOutsideShrunkenSchema() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(1, 1).SetValue("A");
            sourceSheet.Cell(1, 2).SetValue("B");
            sourceSheet.Cell(1, 3).SetValue("C");
            sourceSheet.AddTable("A1:C10", true, "Sales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Table authored = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts).Table!;
                authored.Append(new SortState(
                    new SortCondition { Reference = "A2:B9" },
                    new SortCondition { Reference = "C2:C9" }) {
                    Reference = "A1:C10"
                });
                authored.Save();
            });
            ExcelSheet sheet = document["Data"];

            sheet.ResizeTable("Sales", "A1:A10");

            using var snapshot = SdkPackageSnapshot.Open(document);
            SortState sortState = Assert.Single(snapshot.Worksheet("Data").TableDefinitionParts).Table!.GetFirstChild<SortState>()!;
            Assert.Equal("A1:A10", sortState.Reference!.Value);
            SortCondition condition = Assert.Single(sortState.Elements<SortCondition>());
            Assert.Equal("A2:A9", condition.Reference!.Value);
        }

        [Fact]
        public void Test_ColumnPlan_RejectsFormulaReferenceThatWouldOverflowXfd() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetFormula("XFD1");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.PlanInsertColumns(1));

            Assert.Contains("beyond worksheet limits", exception.Message,
                System.StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_ColumnPlan_RejectsDefinedNameThatWouldOverflowXfd() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.Workbook.DefinedNames = new DefinedNames(
                    new DefinedName { Name = "Edge", Text = "Data!$XFD$1" }));
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.PlanInsertColumns(1));

            Assert.Contains("beyond worksheet limits", exception.Message,
                System.StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_SparklineRemoval_PrunesEmptyExtensionStructuresAndRemainsValid() {
            using var output = new MemoryStream();
            using (var document = ExcelDocument.Create(output)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.AddSparklines("A1:C1", "D1");

                Assert.Equal(1, sheet.RemoveSparklines("D1"));
                Assert.Null(sheet.SdkWorksheetPart().Worksheet!.GetFirstChild<ExtensionList>());
                document.Save();
            }

            output.Position = 0;
            using SpreadsheetDocument package = SpreadsheetDocument.Open(output, false);
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        [Fact]
        public void Test_SparklineClear_PrunesEmptyExtensionStructures() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddSparklines("A1:C2", "D1:D2");

            Assert.Equal(2, sheet.ClearSparklines());

            Assert.Null(sheet.SdkWorksheetPart().Worksheet!.GetFirstChild<ExtensionList>());
        }
    }
}
