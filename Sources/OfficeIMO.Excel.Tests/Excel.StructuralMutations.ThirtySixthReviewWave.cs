using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.OpenXml.Internal;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_MutationSnapshotRoot_RejectsSerializedXmlAtTheConfiguredBoundary() {
            var worksheet = new Worksheet(new SheetData(new Row(new Cell {
                CellReference = "A1",
                CellValue = new CellValue(new string('x', 32_768)),
                DataType = CellValues.String
            })));

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                ExcelSheet.MeasureMutationSnapshotRoot(
                    SdkMarkupEdits.Owned(worksheet),
                    remainingCharacters: 256,
                    maximumCharacters: 256));

            Assert.Contains("MaximumSnapshotCharacters (256)", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_TableResize_RelocatesTotalsCellsToTheNewBottomRow() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = created.AddSheet("Data");
            source.Cell(1, 1).SetValue("Region");
            source.Cell(1, 2).SetValue("Amount");
            source.Cell(2, 1).SetValue("East");
            source.Cell(2, 2).SetValue(10d);
            source.Cell(3, 1).SetValue("West");
            source.Cell(3, 2).SetValue(20d);
            source.AddTable("A1:B4", true, "Sales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using ExcelDocument document = SdkMarkupEdits.EditTableAndLoad(created, "Data", table => {
                table.TotalsRowShown = true;
                table.TotalsRowCount = 1U;
                table.AutoFilter!.Reference = "A1:B3";
            });
            ExcelSheet sheet = document.GetSheet("Data");
            sheet.Cell(4, 1).SetValue("Total");
            sheet.Cell(4, 2).SetFormula("SUBTOTAL(109,Sales[Amount])");

            sheet.ResizeTable("Sales", "A1:B6");

            Assert.True(sheet.Cell(4, 1).GetValue().IsBlank);
            Assert.Equal("Total", sheet.Cell(6, 1).GetValue<string>());
            Assert.Equal("SUBTOTAL(109,Sales[Amount])", sheet.GetFormulaText(6, 2));

            sheet.ResizeTable("Sales", "A1:B3");

            Assert.Equal("Total", sheet.Cell(3, 1).GetValue<string>());
            Assert.Equal("SUBTOTAL(109,Sales[Amount])", sheet.GetFormulaText(3, 2));
            Assert.True(sheet.Cell(6, 1).GetValue().IsBlank);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public async Task Test_QueryRefresh_PreservesTotalsImageAfterDiscardedImageRenumbersMetadata() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authored = created.AddSheet("Data");
            ExcelQueryBackedTableInfo source = created.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "ImageTotals",
                WorksheetName = authored.Name,
                TableName = "ImageResults",
                ColumnNames = new[] { "Region", "Badge" }
            });
            using ExcelDocument document = SdkMarkupEdits.EditTableAndLoad(created, "Data", table => {
                table.Reference = "A1:B3";
                table.TotalsRowShown = true;
                table.TotalsRowCount = 1U;
                table.AutoFilter!.Reference = "A1:B2";
            });
            ExcelSheet sheet = document.GetSheet("Data");
            sheet.SetInCellImage(1, 1, TinyPng, altText: "Discarded header");
            sheet.SetInCellImage(3, 2, TinyPng, altText: "Preserved total");
            var host = new StubQueryHost(new ExcelQueryExecutionResult(
                new[] { "Region", "Badge" },
                new IReadOnlyList<object?>[] {
                    new object?[] { "East", "Ready" },
                    new object?[] { "West", "Ready" }
                }));

            // The workbook was loaded from the edited file, so its query command counts as imported.
            await document.RefreshQueryAsync(
                source.TableName,
                host,
                new ExcelQueryExecutionPolicy { AllowExecution = true, AllowImportedCommands = true });

            ExcelInCellImage image = Assert.Single(sheet.GetInCellImages());
            Assert.Equal("B4", image.CellReference);
            Assert.Equal("Preserved total", image.AltText);
            Assert.Equal(TinyPng, image.Bytes);
            Assert.Equal("Region", sheet.Cell(1, 1).GetValue<string>());
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}
