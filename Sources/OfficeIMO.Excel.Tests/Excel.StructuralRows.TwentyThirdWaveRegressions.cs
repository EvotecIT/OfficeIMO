using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_PreservesBackslashNamesInSharedFormulas() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            ExcelGridRow ownerRow = grid.AppendRow();
            ownerRow.RowIndex = 2U;
            ownerRow.Append(new ExcelGridCell {
                Reference = "A2",
                CellFormula = new ExcelGridFormula(@"\A5+1") {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = 101U,
                    Reference = "A2:A3"
                }
            });
            ExcelGridRow followerRow = grid.AppendRow();
            followerRow.RowIndex = 3U;
            followerRow.Append(new ExcelGridCell {
                Reference = "A3",
                CellFormula = new ExcelGridFormula { FormulaType = ExcelFormulaKind.Shared, SharedIndex = 101U }
            });

            sheet.InsertRows(6);

            ExcelGridFormula[] formulas = ExcelWorksheetScan.CellFormulas(grid).ToArray();
            Assert.Equal(new[] { @"\A5+1", @"\A5+1" }, formulas.Select(item => item.Text));
        }

        [Fact]
        public void Test_StructuralRows_InvalidatesEveryWrapperForEditedWorksheet() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet retained = document.AddSheet("Data");
            retained.Cell(5, 1).SetValue("Five");
            retained.Cell(6, 1).SetValue("Six");
            Assert.Equal("Five", retained.Cell(5, 1).GetValue<string>());
            ExcelSheet editor = document["Data"];
            Assert.NotSame(retained, editor);

            editor.InsertRows(5);

            retained.Cell(5, 1).SetValue("New");
            Assert.Equal("New", editor.Cell(5, 1).GetValue<string>());
            Assert.Equal("Five", retained.Cell(6, 1).GetValue<string>());
            Assert.Equal("Six", retained.Cell(7, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RenumbersSelectionActiveCellId() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                var selection = new Selection {
                    ActiveCell = "B5",
                    ActiveCellId = 1U,
                    SequenceOfReferences = new ListValue<StringValue> {
                        InnerText = "A2 B5"
                    }
                };
                var views = new SheetViews(
                    new SheetView(selection) { WorkbookViewId = 0U });
                worksheet.RemoveAllChildren<SheetViews>();
                worksheet.InsertBefore(views, worksheet.GetFirstChild<SheetData>()!);
            });
            ExcelSheet sheet = document["Data"];

            sheet.DeleteRows(2);

            using var snapshot = SdkPackageSnapshot.Open(document);
            Selection selection = snapshot.Worksheet("Data").Worksheet.GetFirstChild<SheetViews>()!.Descendants<Selection>().Single();
            Assert.Equal("B4", selection.ActiveCell!.Value);
            Assert.Equal("B4", selection.SequenceOfReferences!.InnerText);
            Assert.Equal(0U, selection.ActiveCellId!.Value);
        }

        [Fact]
        public void Test_StructuralRows_InvalidatesInvariantDynamicNameChartCaches() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(1, 1).SetValue("Category");
            sourceSheet.Cell(1, 2).SetValue("Value");
            sourceSheet.Cell(2, 1).SetValue("One");
            sourceSheet.Cell(2, 2).SetValue(1);
            sourceSheet.Cell(3, 1).SetValue("Two");
            sourceSheet.Cell(3, 2).SetValue(2);
            sourceSheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
            using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                package.WorkbookPart!.Workbook.DefinedNames = new DefinedNames(
                    new DefinedName("OFFSET(Data!$A$1,0,0,COUNTA(Data!$A:$A),1)") {
                        Name = "SeriesData"
                    });
                ChartPart chartPart = Assert.Single(package.WorkbookPart.WorksheetParts.Single().DrawingsPart!.ChartParts);
                C.Formula edited = chartPart.ChartSpace.Descendants<C.Formula>()
                    .First(item => item.Parent!.ChildElements.Any(element =>
                        element.LocalName.EndsWith("Cache", System.StringComparison.OrdinalIgnoreCase)));
                edited.Text = "SeriesData";
                Assert.Contains(
                    edited.Parent!.ChildElements,
                    element => element.LocalName.EndsWith("Cache", System.StringComparison.OrdinalIgnoreCase));
            });
            ExcelSheet sheet = document["Data"];

            sheet.DeleteRows(3);

            using var snapshot = SdkPackageSnapshot.Open(document);
            C.Formula formula = Assert.Single(
                Assert.Single(snapshot.Worksheet("Data").DrawingsPart!.ChartParts).ChartSpace.Descendants<C.Formula>(),
                item => item.Text == "SeriesData");
            Assert.Equal("SeriesData", formula.Text);
            Assert.DoesNotContain(
                formula.Parent!.ChildElements,
                element => element.LocalName.EndsWith("Cache", System.StringComparison.OrdinalIgnoreCase));
        }
    }
}
