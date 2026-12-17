using System.Data;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ExcelSheetProtection_TableEditingPreset_AllowsTableWorkflows() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelProtection.TableEditing.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Sales");
                sheet.Cell(2, 1).Value("NA");
                sheet.Cell(2, 2).Value(100);
                sheet.AddTable("A1:B2", true, "Sales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
                sheet.Protect(ExcelSheetProtectionOptions.TableEditing());
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = GetWorksheetPartByName(spreadsheet, "Data");
                SheetProtection protection = worksheetPart.Worksheet.Elements<SheetProtection>().Single();
                Assert.True(protection.Sheet!.Value);
                Assert.False(protection.InsertRows!.Value);
                Assert.False(protection.Sort!.Value);
                Assert.False(protection.AutoFilter!.Value);
                Assert.False(protection.SelectUnlockedCells!.Value);
            }
        }

        [Fact]
        public void Test_ExcelSheetProtection_TableEditingPreset_PersistsThroughDirectTableSave() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelProtection.TableEditingDirectSave.xlsx");
            var table = new DataTable("Sales");
            table.Columns.Add("Region", typeof(string));
            table.Columns.Add("Sales", typeof(int));
            table.Rows.Add("NA", 100);
            table.Rows.Add("EMEA", 200);

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { IncludeHeaderRow = true, Name = "Sales", Style = OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2 }, row: 1, column: 1);
                sheet.Protect(ExcelSheetProtectionOptions.TableEditing());
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = GetWorksheetPartByName(spreadsheet, "Data");
                SheetProtection protection = worksheetPart.Worksheet.Elements<SheetProtection>().Single();
                Assert.True(protection.Sheet!.Value);
                Assert.False(protection.InsertRows!.Value);
                Assert.False(protection.Sort!.Value);
                Assert.False(protection.AutoFilter!.Value);
            }
        }
    }
}
