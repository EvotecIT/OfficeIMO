using OfficeIMO.Excel;
using Xunit;
using TotalsRowFunctionValues = DocumentFormat.OpenXml.Spreadsheet.TotalsRowFunctionValues;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_GetTables_ReturnsSheetMetadata() {
            string filePath = Path.Combine(_directoryWithFiles, "Tables.Catalog.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet1 = document.AddSheet("SheetOne");
                sheet1.Cell(1, 1).Value("Name");
                sheet1.Cell(1, 2).Value("Value");
                sheet1.Cell(2, 1).Value("A");
                sheet1.Cell(2, 2).Value(1d);
                sheet1.AddTable("A1:B2", true, "TableOne", ExcelTableStyle.TableStyleMedium9);

                var sheet2 = document.AddSheet("SheetTwo");
                sheet2.Cell(1, 1).Value("Name");
                sheet2.Cell(1, 2).Value("Value");
                sheet2.Cell(1, 3).Value("Count");
                sheet2.Cell(2, 1).Value("B");
                sheet2.Cell(2, 2).Value(2d);
                sheet2.Cell(2, 3).Value(3);
                sheet2.AddTable("A1:C2", true, "TableTwo", ExcelTableStyle.TableStyleMedium9);
                sheet2.SetTableTotalsByName("TableTwo", new Dictionary<string, ExcelTableTotalsFunction> {
                    ["Value"] = ExcelTableTotalsFunction.Sum,
                    ["Count"] = ExcelTableTotalsFunction.Sum,
                });

                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var tables = document.GetTables().ToList();
                Assert.Equal(2, tables.Count);

                var tableOne = tables.Single(t => t.Name == "TableOne");
                Assert.Equal("A1:B2", tableOne.Range);
                Assert.Equal("SheetOne", tableOne.SheetName);
                Assert.Equal(0, tableOne.SheetIndex);
                Assert.Equal("TableStyleMedium9", tableOne.StyleName);
                Assert.True(tableOne.HasHeaderRow);
                Assert.True(tableOne.HasAutoFilter);
                Assert.False(tableOne.TotalsRowShown);
                Assert.Equal(new[] { "Name", "Value" }, tableOne.Columns.Select(column => column.Name).ToArray());

                var tableTwo = tables.Single(t => t.Name == "TableTwo");
                // SetTableTotalsByName added the totals row below the single data row.
                Assert.Equal("A1:C3", tableTwo.Range);
                Assert.Equal("SheetTwo", tableTwo.SheetName);
                Assert.Equal(1, tableTwo.SheetIndex);
                Assert.True(tableTwo.TotalsRowShown);
                Assert.Equal("sum", tableTwo.Columns.Single(column => column.Name == "Value").TotalsRowFunction);
                Assert.Equal("sum", tableTwo.Columns.Single(column => column.Name == "Count").TotalsRowFunction);
            }

            File.Delete(filePath);
        }
    }
}
