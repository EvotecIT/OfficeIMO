using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RejectsFormulaBackedPivotSourceHeaderDeletion() {
            using var original = ExcelDocument.Create(new MemoryStream());
            string sheetName = CreatePivotSheet(original).Name;
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                WorksheetSource source = Assert.Single(
                    workbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts)).PivotTableCacheDefinitionPart!
                    .PivotCacheDefinition!.CacheSource!.WorksheetSource!;
                source.Reference = null;
                source.Sheet = null;
                source.Name = "PivotSource";
                workbookPart.Workbook.DefinedNames = new DefinedNames(new DefinedName("OFFSET(Data!$A$1,0,0,3,2)") {
                    Name = "PivotSource"
                });
            });
            ExcelSheet sheet = document[sheetName];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(1));

            Assert.Contains("header row", exception.Message);
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                DefinedName definedName = Assert.Single(snapshot.WorkbookPart.Workbook.DefinedNames!.Elements<DefinedName>());
                Assert.Equal("OFFSET(Data!$A$1,0,0,3,2)", definedName.Text);
            }
            Assert.Equal("Region", sheet.Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RewritesSharedChartPartOnlyOnce() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(5, 1).SetValue(1);
            CreateChartOwner(source, "First owner");
            CreateChartOwner(source, "Second owner");
            using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                WorksheetPart Owner(string name) {
                    Sheet entry = package.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>().First(candidate => candidate.Name?.Value == name);
                    return (WorksheetPart)package.WorkbookPart.GetPartById(entry.Id!.Value!);
                }
                ChartPart sharedChartPart = Assert.Single(Owner("First owner").DrawingsPart!.ChartParts);
                sharedChartPart.ChartSpace.Descendants<C.Formula>().First().Text = "Data!A5";
                DrawingsPart secondDrawings = Owner("Second owner").DrawingsPart!;
                ChartPart replacedPart = Assert.Single(secondDrawings.ChartParts);
                string relationshipId = secondDrawings.GetIdOfPart(replacedPart);
                secondDrawings.DeletePart(replacedPart);
                secondDrawings.AddPart(sharedChartPart, relationshipId);
            });
            ExcelSheet data = document["Data"];

            data.InsertRows(5);

            using var snapshot = SdkPackageSnapshot.Open(document);
            ChartPart sharedChartPart = Assert.Single(snapshot.Worksheet("First owner").DrawingsPart!.ChartParts);
            Assert.Equal("Data!A6", sharedChartPart.ChartSpace.Descendants<C.Formula>().First().Text);
            Assert.Equal(sharedChartPart.Uri, Assert.Single(snapshot.Worksheet("Second owner").DrawingsPart!.ChartParts).Uri);
        }

        [Fact]
        public void Test_StructuralRows_ClampsCompletelyDeletedTwoCellAnchor() {
            using var source = ExcelDocument.Create(new MemoryStream());
            string sheetName = CreateDrawingSheet(source).Name;
            using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Xdr.WorksheetDrawing drawing = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.WorksheetDrawing!;
                Xdr.OneCellAnchor oneCellAnchor = Assert.Single(drawing.Elements<Xdr.OneCellAnchor>());
                drawing.Append(new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId("3"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("4"),
                        new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(
                        new Xdr.ColumnId("8"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("10"),
                        new Xdr.RowOffset("0")),
                    oneCellAnchor.GetFirstChild<Xdr.GraphicFrame>()!.CloneNode(true),
                    new Xdr.ClientData()) {
                    EditAs = Xdr.EditAsValues.TwoCell
                });
                oneCellAnchor.Remove();
            });
            ExcelSheet sheet = document[sheetName];

            sheet.DeleteRows(5, 6);

            using var snapshot = SdkPackageSnapshot.Open(document);
            Xdr.TwoCellAnchor retained = Assert.Single(
                snapshot.Worksheet(sheetName).DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>());
            Assert.Equal("4", retained.FromMarker!.RowId!.Text);
            Assert.Equal("4", retained.ToMarker!.RowId!.Text);
            Assert.Empty(document.ValidateOpenXml());
        }

        private static ExcelSheet CreateChartOwner(ExcelDocument document, string name) {
            ExcelSheet sheet = document.AddSheet(name);
            sheet.Cell(1, 1).SetValue("Category");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("One");
            sheet.Cell(2, 2).SetValue(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
            return sheet;
        }
    }
}
