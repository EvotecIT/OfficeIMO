using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RemovesEmptyDataValidationContainer() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(2, 1).SetValue(1);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(
                    new DataValidations(
                        new DataValidation {
                            SequenceOfReferences = new ListValue<StringValue> { InnerText = "A2" }
                        }) {
                        Count = 1U
                    }));
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.DeleteRows(2);

            Assert.Null(sheet.SdkWorksheetPart().Worksheet.GetFirstChild<DataValidations>());
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_RemovesEmptyHyperlinkContainer() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(2, 1).SetValue("Link");
            sheet.SetHyperlink(2, 1, "https://example.com", style: false);

            sheet.DeleteRows(2);

            Assert.Null(sheet.SdkWorksheetPart().Worksheet.GetFirstChild<Hyperlinks>());
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_PreflightsCellWatchReferences() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(
                    new CellWatches(new CellWatch { CellReference = $"A{ExcelA1.MaxRows}" })));
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            CellWatch watch = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<CellWatch>());
            Assert.Equal($"A{ExcelA1.MaxRows}", watch.CellReference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_ClampsDeletedOneCellDrawingAnchor() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Category");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("One");
            sheet.Cell(2, 2).SetValue(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
            Assert.Single(
                sheet.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>());

            sheet.DeleteRows(5);

            Xdr.OneCellAnchor shifted = Assert.Single(
                sheet.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>());
            Assert.Equal("4", shifted.FromMarker!.RowId!.Text);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_InvalidatesNamedChartSourceCaches() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(1, 1).SetValue("Category");
            sourceSheet.Cell(1, 2).SetValue("Value");
            sourceSheet.Cell(2, 1).SetValue("One");
            sourceSheet.Cell(2, 2).SetValue(1);
            sourceSheet.Cell(3, 1).SetValue("Two");
            sourceSheet.Cell(3, 2).SetValue(2);
            source.SetNamedRange("MySeries", "'Data'!$B$2:$B$3", save: false);
            sourceSheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                ChartPart chartPart = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts);
                C.Formula cachedFormula = chartPart.ChartSpace.Descendants<C.Formula>()
                    .First(formula => formula.Parent!.ChildElements.Any(element =>
                        element.LocalName.EndsWith("Cache", System.StringComparison.OrdinalIgnoreCase)));
                cachedFormula.Text = "MySeries";
                Assert.Contains(
                    cachedFormula.Parent!.ChildElements,
                    element => element.LocalName.EndsWith("Cache", System.StringComparison.OrdinalIgnoreCase));
            });
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.InsertRows(2);

            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            DefinedName name = Assert.Single(snapshot.WorkbookPart.Workbook!.DefinedNames!.Elements<DefinedName>());
            Assert.Equal("'Data'!$B$3:$B$4", name.Text);
            C.Formula namedFormula = Assert.Single(
                Assert.Single(snapshot.Worksheet("Data").DrawingsPart!.ChartParts).ChartSpace!.Descendants<C.Formula>(),
                formula => formula.Text == "MySeries");
            Assert.Equal("MySeries", namedFormula.Text);
            Assert.DoesNotContain(
                namedFormula.Parent!.ChildElements,
                element => element.LocalName.EndsWith("Cache", System.StringComparison.OrdinalIgnoreCase));
        }
    }
}
